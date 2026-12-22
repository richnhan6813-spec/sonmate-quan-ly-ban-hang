/**
 * QUẢN LÝ KHO UNICITY - ứng dụng web (điện thoại + máy tính)
 * Dán vào Apps Script gắn với file "Quản lý kho Unicity" (Tiện ích mở rộng > Apps Script).
 * Dữ liệu nằm trong chính file Google Sheets này.
 */
var TZ = 'Asia/Ho_Chi_Minh';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quản lý kho')
    .addItem('Khởi tạo tài khoản quản trị', 'khoiTaoAdmin')
    .addItem('Đặt lại mật khẩu một tài khoản', 'datLaiMatKhau')
    .addToUi();
}

function doGet() {
  return HtmlService.createHtmlOutput(HTML_)
    .setTitle('Quản lý kho Unicity')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- giao diện (nhúng sẵn, không cần file Index riêng) ---------- */
var HTML_ = String.raw`<!DOCTYPE html>
<html lang="vi">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#065f46">
<title>Quản lý kho Unicity</title>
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
.pb{height:8px;background:#e2e8f0;border-radius:99px;overflow:hidden}.pb i{display:block;height:100%;background:var(--p);border-radius:99px}
.note{background:#f1f5f9;border-radius:10px;padding:10px 12px;margin:8px 0;font-size:14px}.note.ok{background:var(--p4);color:var(--p2)}
.nw{padding:6px 0;border-top:1px solid var(--line);font-size:14px}
#cp{position:fixed;left:0;right:0;bottom:0;z-index:30;height:18px;line-height:18px;text-align:center;font-size:10.5px;color:#94a3b8;background:rgba(255,255,255,.9);pointer-events:none;padding-bottom:env(safe-area-inset-bottom);box-sizing:content-box}
#bn{bottom:18px}
.cb{position:relative;grid-column:1/-1}.dd{position:absolute;left:0;right:0;top:calc(100% + 4px);z-index:40;background:#fff;border:1px solid var(--line);border-radius:12px;box-shadow:0 10px 30px rgba(15,23,42,.18);max-height:260px;overflow:auto;-webkit-overflow-scrolling:touch}
.dd .o{display:flex;justify-content:space-between;gap:10px;align-items:center;padding:11px 12px;border-bottom:1px solid var(--line);cursor:pointer;font-size:14.5px}.dd .o:last-child{border-bottom:0}.dd .o:hover,.dd .o:active{background:var(--p4)}
.dd .o small{color:var(--mut);white-space:nowrap}.dd .o.add{color:var(--p2);font-weight:700;background:var(--p4)}
#brandN{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;min-width:0}
.hero2{display:flex;justify-content:space-between;gap:16px;flex-wrap:wrap;align-items:flex-end;padding:20px;border-radius:18px;color:#fff;background:linear-gradient(135deg,#065f46,#059669 60%,#34d399);box-shadow:0 8px 24px rgba(4,120,87,.25);margin-bottom:14px}
.hero2 small{opacity:.85;font-size:12.5px}.hero2 .hl small{text-transform:capitalize}.hero2 h2{font-size:22px;font-weight:780;margin:2px 0}.hero2 p{margin:0;opacity:.9;font-weight:600}
.hero2 .hr{text-align:right;background:rgba(255,255,255,.14);padding:12px 16px;border-radius:14px;min-width:170px}.hero2 .hr b{display:block;font-size:24px;font-weight:800;letter-spacing:-.01em}.hero2 .hr span{font-size:12.5px;opacity:.9}
.qa{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:14px}
.qa button{position:relative;display:flex;flex-direction:column;align-items:center;gap:8px;padding:14px 6px;border:0;border-radius:14px;background:#fff;box-shadow:var(--sh);font-weight:650;font-size:13px;cursor:pointer;color:var(--ink)}
.qa button svg{width:26px;height:26px;padding:9px;box-sizing:content-box;border-radius:12px;background:var(--p4);color:var(--p)}.qa button:active{transform:scale(.97)}
.qa button i{position:absolute;top:6px;right:8px;min-width:20px;height:20px;border-radius:99px;background:var(--red);color:#fff;font-style:normal;font-size:11px;font-weight:700;display:flex;align-items:center;justify-content:center;padding:0 5px}
.kp4{display:grid;grid-template-columns:repeat(2,1fr);gap:12px;margin-bottom:14px}
.kp{background:#fff;border-radius:14px;box-shadow:var(--sh);padding:14px 16px;border-left:4px solid var(--line)}.kp.g{border-color:var(--p)}.kp.b{border-color:var(--blue)}.kp.a{border-color:var(--amb)}
.kp small{color:var(--mut);font-size:12.5px;font-weight:600;display:block}.kp b{display:block;font-size:19px;font-weight:780;margin:4px 0 2px;letter-spacing:-.01em}.kp span{font-size:12px;color:var(--mut)}
.kp em{font-style:normal;font-weight:700}.kp em.up{color:var(--p)}.kp em.dn{color:var(--red)}
.pn{background:#fff;border-radius:14px;box-shadow:var(--sh);padding:16px;margin-bottom:14px}.pn.warn{border:1px solid #fde68a;background:#fffbeb}
.ph{display:flex;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px}.ph a{color:var(--p);font-weight:650;text-decoration:none;font-size:13.5px;white-space:nowrap}
.row2{display:grid;gap:14px;grid-template-columns:1fr}.row2 .pn{margin-bottom:0}.row2{margin-bottom:14px}
.mini{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin:4px 0 8px}.mini div{background:var(--bg);border-radius:10px;padding:10px 12px}.mini small{display:block;color:var(--mut);font-size:12px;font-weight:600}.mini b{font-size:17px;font-weight:760}.mini b.gr{color:var(--p)}
.tip{margin-top:10px;padding:10px 12px;border-radius:10px;background:var(--p4);color:var(--p2);font-size:13.5px}
.rm{padding:10px 0;border-top:1px solid #fde68a}.rm:first-of-type{border-top:0}.ab{display:flex;gap:8px;flex-wrap:wrap;margin-top:8px}.ab a{text-decoration:none}
.rk{display:inline-flex;width:22px;height:22px;margin-right:8px;border-radius:50%;background:var(--p4);color:var(--p2);font-size:12px;font-weight:800;align-items:center;justify-content:center}
.chips{display:flex;gap:8px;overflow:auto;margin-bottom:12px;padding-bottom:2px}.chips button{flex:none;border:1px solid var(--line);background:#fff;border-radius:99px;padding:8px 14px;font-weight:650;font-size:13.5px;cursor:pointer;min-height:38px}.chips button.on{background:var(--p);border-color:var(--p);color:#fff}
.chart .v{font-size:10.5px;font-weight:650;color:var(--ink);margin-bottom:3px;min-height:14px}
@media(max-width:520px){.doc{padding:16px}.doc h1{font-size:20px}.doc table th,.doc table td{font-size:13px;padding:6px}}
.doc{max-width:100%;overflow-x:auto}.doc .hd>div:first-child{min-width:0;overflow-wrap:anywhere}.doc .hd>div:last-child{flex:none;max-width:42%}
.dh{font-size:12.5px;font-weight:700;color:var(--mut);text-transform:uppercase;letter-spacing:.04em;margin:16px 2px 8px}.lic{flex:none;width:38px;height:38px;border-radius:12px;display:flex;align-items:center;justify-content:center;background:var(--p4);color:var(--p)}.lic.b{background:#dbeafe;color:var(--blue)}.lic.a{background:#fef3c7;color:var(--amb)}.lic.r{background:#fee2e2;color:var(--red)}.lic.p{background:#ede9fe;color:#7c3aed}.lsi .li{justify-content:flex-start;gap:12px}.lsi .l{flex:1}.lsi .r{margin-left:auto}
@media(min-width:760px){.kp4{grid-template-columns:repeat(4,1fr)}.row2{grid-template-columns:1fr 1fr}.hero2 h2{font-size:26px}.kpi b{font-size:22px}.grid{grid-template-columns:repeat(2,1fr)}.kpis{grid-template-columns:repeat(4,1fr)}.auth .hero{display:flex}}
@media(min-width:900px){
 #side{display:flex;flex-direction:column;position:sticky;top:0;height:calc(100vh - 18px);width:248px;flex:none;background:#fff;border-right:1px solid var(--line);padding:18px 12px}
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
 .line .cb{grid-column:auto}.line .lm{grid-column:auto}.line .ft{grid-column:auto;flex-direction:column;align-items:flex-end;gap:4px;justify-content:center}
 .line.p3{grid-template-columns:1fr 90px 150px 1fr}
 .line:not(.p3){grid-template-columns:1fr 90px 1fr}
 .ov{align-items:center}.sheet{border-radius:18px}
}
@media(min-width:1300px){.grid{grid-template-columns:repeat(3,1fr)}}
@media print{body{background:#fff}#side,#top,#bn,#cp,.noprint,#toast{display:none!important}main{padding:0;max-width:none}.doc{border:0;padding:0;max-width:none}}
</style>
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
<symbol id="i-heart" viewBox="0 0 24 24"><path d="M12 20s-7-4.4-9-9a5 5 0 019-3 5 5 0 019 3c-2 4.6-9 9-9 9z"/></symbol>
<symbol id="i-send" viewBox="0 0 24 24"><path d="M21 3L10 14M21 3l-7 18-4-7-7-4 18-7z"/></symbol>
<symbol id="i-clock" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></symbol>
<symbol id="i-back" viewBox="0 0 24 24"><path d="M15 18l-6-6 6-6"/></symbol>
</defs></svg>

<div id="login" class="auth hidden">
 <div class="hero"><h1>Quản lý kho<br>Unicity</h1><p>Theo dõi tồn kho, bán hàng, cho mượn và trả hàng trên một nơi duy nhất, dùng được cả trên điện thoại và máy tính.</p>
  <ul><li>✓ Tồn kho cập nhật tức thì</li><li>✓ In hóa đơn, phiếu mượn, phiếu trả</li><li>✓ Phân quyền quản trị / nhân viên</li></ul></div>
 <div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>Quản lý kho Unicity</div>
  <h2 class="pt">Đăng nhập</h2><p class="sub">Nhập tài khoản được cấp để tiếp tục.</p>
  <label>Tên đăng nhập</label><input id="lu" autocomplete="username" autocapitalize="none" spellcheck="false">
  <label>Mật khẩu</label><div class="pw"><input id="lp" type="password" autocomplete="current-password"><button type="button" id="lpe" aria-label="Hiện mật khẩu"><svg class="i"><use href="#i-eye"/></svg></button></div>
  <div id="lmsg" class="err"></div>
  <button id="lbtn" class="btn block">Đăng nhập</button>
 </div></div>
</div>

<div id="chpw" class="auth hidden"><div class="form"><div class="box">
  <div class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span>Quản lý kho Unicity</div>
  <h2 class="pt">Đổi mật khẩu</h2><p class="sub" id="chnote">Lần đăng nhập đầu tiên cần đặt mật khẩu mới, tối thiểu 8 ký tự.</p>
  <label>Mật khẩu hiện tại</label><input id="po" type="password" autocomplete="current-password">
  <label>Mật khẩu mới</label><input id="pn" type="password" autocomplete="new-password">
  <label>Nhập lại mật khẩu mới</label><input id="pn2" type="password" autocomplete="new-password">
  <div id="pmsg" class="err"></div>
  <button id="pbtn" class="btn block">Lưu mật khẩu</button>
  <button id="pcancel" class="btn sec block hidden" style="margin-top:10px">Hủy</button>
</div></div></div>

<div id="app" class="hidden">
 <aside id="side"><div class="brand"><span class="logo"><span class="m"><svg class="i"><use href="#i-box"/></svg></span></span><span id="brandN">Quản lý kho</span></div><nav id="snav"></nav><div class="me"><b id="meN"></b><div class="mut" id="meR"></div><button class="btn sec sm block" id="sout" style="margin-top:10px"><svg class="i"><use href="#i-out"/></svg>Đăng xuất</button></div></aside>
 <div id="wrap"><header id="top"><b id="ttl">Unicity</b><button class="btn sec sm" id="tout"><svg class="i"><use href="#i-out"/></svg></button></header><main id="main"></main></div>
 <nav id="bn"></nav>
</div>
<div id="cp">copyright by sonmate!</div>
<div id="toast" class="hidden"></div>
<div id="ovl" class="ov hidden"></div>

<script>
var S = {token: null, name: '', role: '', cfg: {}, prods: [], cust: [], view: ''};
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
function applyBrand() {
  var n = (S.cfg && S.cfg.ten) || '';
  $('brandN').textContent = n || 'Quản lý kho';
  document.title = n || 'Quản lý kho';
}
function startApp() {
  call('me').then(function (me) {
    S.name = me.name; S.role = me.role; S.cfg = me.cfg; applyBrand();
    $('meN').textContent = me.name; $('meR').textContent = me.role === 'admin' ? 'Quản trị viên' : 'Nhân viên';
    $('app').classList.remove('hidden');
    return Promise.all([call('products'), call('customers')]);
  }).then(function (r) { S.prods = r[0]; S.cust = r[1]; buildNav();
    if (S.role === 'admin' && !S.cfg.ten && !load('npp_nag')) { save('npp_nag', '1'); go('luu'); toast('Hãy nhập thông tin nhà phân phối để in lên hóa đơn.'); } else go('home');
  }).catch(function (e) { toast(e.message, true); });
}

/* ----- điều hướng ----- */
var NAV = [['home', 'Tổng quan', 'home'], ['ban', 'Bán hàng', 'cart'], ['kho', 'Kho hàng', 'box'], ['sp', 'Sản phẩm', 'tag'], ['kh', 'Khách hàng', 'users'], ['muon', 'Cho mượn', 'hand'], ['tra', 'Trả hàng', 'ret'], ['gc', 'Chăm sóc giảm cân', 'heart'], ['nhap', 'Nhập hàng', 'in'], ['hd', 'Hóa đơn', 'doc'], ['ls', 'Lịch sử', 'clock'], ['luu', 'Lưu trữ & cài đặt', 'cog']];
var MAIN = ['home', 'ban', 'kho', 'muon'];
function title(v) { for (var i = 0; i < NAV.length; i++) if (NAV[i][0] === v) return NAV[i][1]; return ''; }
function buildNav() {
  $('snav').innerHTML = NAV.map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('');
  $('bn').innerHTML = NAV.filter(function (n) { return MAIN.indexOf(n[0]) >= 0; }).map(function (n) { return '<a data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</a>'; }).join('') + '<a id="more">' + ic('more') + 'Thêm</a>';
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.onclick = function () { go(a.getAttribute('data-v')); }; });
  $('more').onclick = function () {
    sheet('<h3 style="margin-bottom:6px">Chức năng khác</h3>' + NAV.filter(function (n) { return MAIN.indexOf(n[0]) < 0; }).map(function (n) { return '<div class="mi" data-v="' + n[0] + '">' + ic(n[2]) + n[1] + '</div>'; }).join(''));
    Array.prototype.forEach.call($('ovl').querySelectorAll('.mi'), function (a) { a.onclick = function () { closeSheet(); go(a.getAttribute('data-v')); }; });
  };
}
function go(v, arg) {
  S.view = v; S.mode = ''; $('ttl').textContent = title(v);
  Array.prototype.forEach.call(document.querySelectorAll('#snav a,#bn a[data-v]'), function (a) { a.classList.toggle('on', a.getAttribute('data-v') === v); });
  $('more').classList.toggle('on', MAIN.indexOf(v) < 0);
  $('main').innerHTML = skel(); window.scrollTo(0, 0);
  Promise.resolve(V[v](arg)).catch(function (e) { $('main').innerHTML = '<div class="card">' + esc(e.message) + '</div>'; });
}
function head(t, s, extra) { return '<div class="bar"><div><h2 class="pt">' + t + '</h2>' + (s ? '<p class="sub">' + s + '</p>' : '') + '</div>' + (extra || '') + '</div>'; }
function reload() { return Promise.all([call('products'), call('customers')]).then(function (r) { S.prods = r[0]; S.cust = r[1]; }); }
function dl() {
  return '<datalist id="dlp">' + S.prods.map(function (p) { return '<option value="' + esc(p.ma + ' - ' + p.ten) + '">'; }).join('') + '</datalist><datalist id="dlc">' + S.cust.map(function (c) { return '<option value="' + esc(c.ten) + '">'; }).join('') + '</datalist>';
}
function maOf(v) { return String(v || '').split(' - ')[0].trim(); }
function prodOf(ma) { for (var i = 0; i < S.prods.length; i++) if (S.prods[i].ma === ma) return S.prods[i]; return null; }

/* ----- dòng hàng ----- */
function norm(t) { return String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'd').toLowerCase().trim(); }
function resolveMa(v) {
  var ma = maOf(v); if (prodOf(ma)) return ma;
  var n = norm(v);
  for (var i = 0; i < S.prods.length; i++) if (norm(S.prods[i].ten) === n || norm(S.prods[i].ma) === n) return S.prods[i].ma;
  return ma;
}
function priceKey() {
  if (S.mode === 'nhap') return 'npp';
  var l = $('f_loai') ? $('f_loai').value : '';
  return l === 'KHTT' ? 'khtt' : l === 'NPP' ? 'npp' : l ? 'le' : '';
}
function nextMa() {
  var mx = 0; S.prods.forEach(function (p) { var m = /^SP(\d+)$/.exec(p.ma); if (m) mx = Math.max(mx, +m[1]); });
  return 'SP' + ('000' + (mx + 1)).slice(-3);
}
function newProd(text, done) {
  sheet('<h3>Thêm sản phẩm mới</h3><p class="mut" style="margin:4px 0 0">Khai báo một lần, sau đó chọn được ở mọi phiếu.</p><div class="row"><div><label>Mã sản phẩm</label><input id="n_ma" autocapitalize="characters" value="' + esc(nextMa()) + '"></div><div><label>ĐVT</label><input id="n_dvt" value="Hộp"></div></div><label>Tên sản phẩm</label><input id="n_ten" value="' + esc(text) + '"><label>Nhóm (không bắt buộc)</label><input id="n_nhom">' +
    '<div class="row"><div><label>Giá NPP (giá nhập)</label><input id="n_npp" type="number" inputmode="numeric"></div><div><label>Giá KHTT</label><input id="n_khtt" type="number" inputmode="numeric"></div></div><div class="row"><div><label>Giá bán lẻ</label><input id="n_le" type="number" inputmode="numeric"></div><div><label>PV / đơn vị</label><input id="n_pv" type="number" inputmode="decimal"></div></div><label>Số lượng đang có trong kho</label><input id="n_dau" type="number" inputmode="decimal" placeholder="0"><div class="row" style="margin-top:16px"><button class="btn sec" id="n_x">Hủy</button><button class="btn" id="n_ok">Lưu sản phẩm</button></div>');
  $('n_x').onclick = closeSheet;
  $('n_ok').onclick = function () {
    var ma = $('n_ma').value.trim();
    if (prodOf(ma)) { toast('Mã ' + ma + ' đã có, hãy đổi mã khác.', true); return; }
    guard($('n_ok'), function () {
      return call('saveProduct', {ma: ma, ten: $('n_ten').value, nhom: $('n_nhom').value, dvt: $('n_dvt').value, npp: $('n_npp').value, khtt: $('n_khtt').value, le: $('n_le').value, pv: $('n_pv').value, dau: $('n_dau').value}).then(reload).then(function () { closeSheet(); toast('Đã thêm sản phẩm ' + ma); done(ma); });
    });
  };
}
function combo(inp, dd, after) {
  function show() {
    var q = norm(inp.value), k = priceKey(), items = S.prods.filter(function (p) { return !q || norm(p.ma + ' ' + p.ten).indexOf(q) >= 0; }).slice(0, 40);
    var exact = S.prods.some(function (p) { return norm(p.ma) === q || norm(p.ten) === q || norm(p.ma + ' - ' + p.ten) === q; });
    dd.innerHTML = items.map(function (p) { return '<div class="o" data-m="' + esc(p.ma) + '"><span><b>' + esc(p.ma) + '</b> ' + esc(p.ten) + '</span>' + (k ? '<small>' + fmt(p[k]) + '</small>' : '') + '</div>'; }).join('') +
      (exact ? '' : '<div class="o add" data-new="1">+ Thêm sản phẩm mới' + (inp.value.trim() ? ' “' + esc(inp.value.trim()) + '”' : '') + '</div>');
    dd.classList.remove('hidden');
  }
  var t;
  inp.addEventListener('focus', show); inp.addEventListener('input', show);
  inp.addEventListener('blur', function () { t = setTimeout(function () { dd.classList.add('hidden'); }, 250); });
  dd.addEventListener('mousedown', function (e) { e.preventDefault(); });
  dd.addEventListener('click', function (e) {
    var o = e.target.closest('.o'); if (!o) return; clearTimeout(t);
    if (o.getAttribute('data-new')) { dd.classList.add('hidden'); var txt = inp.value.trim(); newProd(txt, function (ma) { inp.value = ma + ' - ' + prodOf(ma).ten; after(); }); return; }
    var p = prodOf(o.getAttribute('data-m')); inp.value = p.ma + ' - ' + p.ten; dd.classList.add('hidden'); after();
    var sl = inp.closest('.line').querySelector('.ls'); if (sl) sl.focus();
  });
}
function addLine(box, withPrice, ph) {
  var d = document.createElement('div'); d.className = 'line' + (withPrice ? ' p3' : '');
  d.innerHTML = '<div class="cb"><input class="lm" autocomplete="off" placeholder="Chọn hoặc gõ tên sản phẩm"><div class="dd hidden"></div></div><input class="ls" type="number" inputmode="decimal" min="0" step="any" placeholder="SL">' +
    (withPrice ? '<input class="lg" type="number" inputmode="numeric" min="0" placeholder="' + (ph || 'Giá (tùy chọn)') + '">' : '') +
    '<div class="ft"><span class="info"></span><button class="x" type="button" aria-label="Xóa dòng">' + ic('x') + '</button></div>';
  d.querySelector('.x').onclick = function () { d.remove(); sum(); };
  Array.prototype.forEach.call(d.querySelectorAll('input'), function (i) { i.oninput = sum; });
  combo(d.querySelector('.lm'), d.querySelector('.dd'), sum);
  box.appendChild(d);
}
function readLines(box) {
  return Array.prototype.map.call(box.querySelectorAll('.line'), function (d) {
    var g = d.querySelector('.lg');
    return {ma: resolveMa(d.querySelector('.lm').value), sl: d.querySelector('.ls').value, gia: g ? g.value : ''};
  }).filter(function (i) { return i.ma || i.sl; });
}
function sum() {
  var box = $('lines'); if (!box) return;
  var loai = $('f_loai') ? $('f_loai').value : 'Lẻ', k = S.mode === 'nhap' ? 'npp' : loai === 'KHTT' ? 'khtt' : loai === 'NPP' ? 'npp' : 'le', t = 0, pv = 0;
  Array.prototype.forEach.call(box.querySelectorAll('.line'), function (d) {
    var ma = resolveMa(d.querySelector('.lm').value), p = prodOf(ma), sl = +d.querySelector('.ls').value || 0, g = d.querySelector('.lg'), info = d.querySelector('.info');
    if (!p) { info.textContent = ''; return; }
    if (g && S.mode === 'nhap') g.placeholder = 'Giá NPP';
    var gia = g && g.value !== '' ? +g.value : p[k], tt2 = gia * sl;
    if (g) { t += tt2; pv += p.pv * sl; info.innerHTML = fmt(gia) + ' × ' + sl + ' = <b>' + fmt(tt2) + ' đ</b>'; } else info.textContent = p.dvt || '';
  });
  var el = $('tong'); if (el) el.textContent = fmt(t) + ' đ' + (pv ? '  ·  ' + fmt(pv) + ' PV' : '');
}

var V = {};
/* ----- tổng quan ----- */
/* ----- chăm sóc giảm cân ----- */
function wlChart(d) {
  var pts = d.pts, W = 320, H = 170, L = 38, R = 10, T = 10, B = 24;
  var ns = pts.map(function (p) { return p.n; }), ws = pts.map(function (p) { return p.w; }).concat([d.muc]);
  if (d.proj) { ns.push(d.proj[1].n); ws.push(d.proj[0].w); }
  var n0 = Math.min.apply(null, ns), n1 = Math.max.apply(null, ns), w0 = Math.min.apply(null, ws) - 1, w1 = Math.max.apply(null, ws) + 1;
  if (n1 === n0) n1 = n0 + 1;
  function X(n) { return L + (n - n0) / (n1 - n0) * (W - L - R); }
  function Y(w) { return T + (w1 - w) / (w1 - w0) * (H - T - B); }
  var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" style="width:100%;height:auto;display:block">';
  for (var i = 0; i <= 3; i++) { var w = w0 + (w1 - w0) * i / 3; s += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + Y(w) + '" y2="' + Y(w) + '" stroke="#e2e8f0"/><text x="' + (L - 5) + '" y="' + (Y(w) + 4) + '" font-size="10" fill="#64748b" text-anchor="end">' + w.toFixed(1) + '</text>'; }
  s += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + Y(d.muc) + '" y2="' + Y(d.muc) + '" stroke="#d97706" stroke-dasharray="4 3"/><text x="' + (W - R) + '" y="' + (Y(d.muc) - 4) + '" font-size="10" fill="#d97706" text-anchor="end">Mục tiêu ' + d.muc + '</text>';
  if (d.proj) s += '<line x1="' + X(d.proj[0].n) + '" y1="' + Y(d.proj[0].w) + '" x2="' + X(d.proj[1].n) + '" y2="' + Y(d.proj[1].w) + '" stroke="#2563eb" stroke-dasharray="5 4" stroke-width="2"/><circle cx="' + X(d.proj[1].n) + '" cy="' + Y(d.proj[1].w) + '" r="4" fill="#2563eb"/><text x="' + Math.min(X(d.proj[1].n), W - R) + '" y="' + (H - 8) + '" font-size="10" fill="#2563eb" text-anchor="end">' + esc(d.eta.slice(0, 5)) + '</text>';
  s += '<polyline fill="none" stroke="#047857" stroke-width="2.2" points="' + pts.map(function (p) { return X(p.n) + ',' + Y(p.w); }).join(' ') + '"/>';
  pts.forEach(function (p) { s += '<circle cx="' + X(p.n) + '" cy="' + Y(p.w) + '" r="3.2" fill="#047857"/>'; });
  s += '<text x="' + L + '" y="' + (H - 8) + '" font-size="10" fill="#64748b">' + esc(pts[0].d) + '</text></svg>';
  return s;
}
function wlStatus(r) {
  if (r.reached) return '<span class="tag ok">Đã đạt mục tiêu</span>';
  if (r.du) return '<span class="tag">Dự kiến ' + esc(r.eta) + '</span>';
  return '<span class="tag low">Chưa đủ dữ liệu</span>';
}
function ltTag(lt) {
  if (!lt) return '';
  var t = lt.left < 0 ? 'Hết liệu trình ' + (-lt.left) + ' ngày' : lt.left === 0 ? 'Hết liệu trình hôm nay' : 'Liệu trình còn ' + lt.left + ' ngày';
  return '<span class="tag ' + (lt.st === 'het' ? 'out' : lt.st === 'sap' ? 'low' : 'ok') + '">' + t + '</span>';
}
function nhacMsg(ten, lt, end, left) {
  return 'Chào ' + ten + ', ' + lt + ' của bạn ' + (left < 0 ? 'đã hết từ ngày ' + end : 'sẽ hết vào ngày ' + end) + '. Bạn có muốn tiếp tục dùng để giữ kết quả không ạ? Mình hỗ trợ ngay nhé.' + (S.cfg && S.cfg.ten ? ' - ' + S.cfg.ten : '');
}
function copyText(t) {
  function fb() { var x = document.createElement('textarea'); x.value = t; x.style.position = 'fixed'; x.style.opacity = '0'; document.body.appendChild(x); x.select(); try { document.execCommand('copy'); toast('Đã sao chép lời nhắn.'); } catch (e) { toast('Không sao chép được.', true); } x.remove(); }
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(t).then(function () { toast('Đã sao chép lời nhắn.'); }, fb); else fb();
}
function nhacBtns(sdt, msg) {
  var n = String(sdt || '').replace(/[^0-9]/g, '');
  return '<div class="ab">' + (n ? '<a class="btn soft sm" href="tel:' + n + '">Gọi</a><a class="btn soft sm" target="_blank" rel="noopener" href="https://zalo.me/' + n + '">Zalo</a>' : '') + '<button class="btn sec sm" data-copy="' + esc(msg) + '">Sao chép lời nhắn</button></div>';
}
function bindCopy(root) { Array.prototype.forEach.call(root.querySelectorAll('button[data-copy]'), function (b) { b.onclick = function (e) { e.stopPropagation(); copyText(b.getAttribute('data-copy')); }; }); }
V.gc = function () {
  return call('wlList').then(function (list) {
    var fl = 'all';
    var nTai = list.filter(function (r) { return r.lt && r.lt.st !== 'con'; }).length, nCan = list.filter(function (r) { return !r.reached && r.ago >= 3; }).length;
    $('main').innerHTML = head('Chăm sóc giảm cân', list.length + ' khách đang theo dõi', '<button class="btn" id="addg">' + ic('plus') + 'Thêm khách</button>') +
      '<div class="chips" id="gf"><button class="on" data-f="all">Tất cả (' + list.length + ')</button><button data-f="tai">Nhắc liệu trình (' + nTai + ')</button><button data-f="can">Nhắc cân (' + nCan + ')</button></div>' +
      '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm tên hoặc số điện thoại"></div><div id="gl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase(), l = list.filter(function (r) {
        if (fl === 'tai' && !(r.lt && r.lt.st !== 'con')) return false;
        if (fl === 'can' && !(!r.reached && r.ago >= 3)) return false;
        return (r.ten + ' ' + r.sdt).toLowerCase().indexOf(q) >= 0;
      });
      if (fl === 'tai') l.sort(function (a, b) { return a.lt.left - b.lt.left; });
      $('gl').innerHTML = l.map(function (r) {
        var nb = r.lt && r.lt.st !== 'con' ? nhacBtns(r.sdt, nhacMsg(r.ten, r.lt.ten, r.lt.end, r.lt.left)) : '';
        return '<div class="card click" data-m="' + esc(r.ma) + '" style="margin:0"><div class="li"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + r.can0 + ' → ' + r.cur + ' kg · mục tiêu ' + r.muc + ' kg</span></div><div class="r">' + wlStatus(r) + '</div></div>' +
          '<div class="pb" style="margin:10px 0 6px"><i style="width:' + r.prog + '%"></i></div><div class="mut">' + (r.mat >= 0 ? 'Đã giảm ' + r.mat : 'Tăng ' + (-r.mat)) + ' kg · còn ' + r.conlai + ' kg · cân gần nhất ' + (r.ago <= 0 ? 'hôm nay' : r.ago + ' ngày trước') + '</div>' +
          (r.lt ? '<div style="margin-top:8px">' + ltTag(r.lt) + '</div>' : '') + nb + '</div>';
      }).join('');
      if (!l.length) $('gl').innerHTML = '<div style="grid-column:1/-1">' + empty('users', fl === 'all' ? 'Chưa có khách giảm cân. Bấm "Thêm khách" để nhập thông tin ban đầu.' : 'Hiện không có khách nào cần nhắc.') + '</div>';
      Array.prototype.forEach.call($('gl').querySelectorAll('.card'), function (c) { c.onclick = function () { wlDetail(c.getAttribute('data-m')); }; });
      bindCopy($('gl'));
      Array.prototype.forEach.call($('gl').querySelectorAll('.ab a'), function (x) { x.onclick = function (e) { e.stopPropagation(); }; });
    }
    Array.prototype.forEach.call($('gf').querySelectorAll('button'), function (b) { b.onclick = function () { fl = b.getAttribute('data-f'); Array.prototype.forEach.call($('gf').querySelectorAll('button'), function (x) { x.classList.toggle('on', x === b); }); draw(); }; });
    $('q').oninput = draw; $('addg').onclick = function () { wlForm(null); }; draw();
  });
};
function wlForm(d) {
  var c = d ? d.info : {ma: '', ten: '', sdt: '', tuoi: '', gt: 'Nữ', cao: '', can0: '', muc: '', ghichu: ''};
  sheet('<h3>' + (d ? 'Sửa thông tin' : 'Thêm khách giảm cân') + '</h3><label>Họ tên</label><input id="g_ten" value="' + esc(c.ten) + '" list="dlc"><div class="row"><div><label>Điện thoại</label><input id="g_sdt" inputmode="tel" value="' + esc(c.sdt) + '"></div><div><label>Giới tính</label><select id="g_gt"><option>Nữ</option><option>Nam</option></select></div></div>' +
    '<div class="row"><div><label>Tuổi</label><input id="g_tuoi" type="number" inputmode="numeric" value="' + esc(c.tuoi) + '"></div><div><label>Chiều cao (cm)</label><input id="g_cao" type="number" inputmode="decimal" value="' + esc(c.cao) + '"></div></div>' +
    '<div class="row"><div><label>Cân nặng ban đầu (kg)</label><input id="g_c0" type="number" inputmode="decimal" step="0.1" value="' + esc(c.can0) + '"></div><div><label>Cân cần đạt (kg)</label><input id="g_muc" type="number" inputmode="decimal" step="0.1" value="' + esc(c.muc) + '"></div></div>' +
    (d ? '' : '<label>Ngày bắt đầu</label><input id="g_bd" type="date" value="' + today() + '">') + '<label>Ghi chú</label><input id="g_gc" value="' + esc(c.ghichu) + '"><div class="row" style="margin-top:16px"><button class="btn sec" id="g_x">Đóng</button><button class="btn" id="g_ok">Lưu</button></div>');
  $('g_gt').value = c.gt || 'Nữ';
  $('g_x').onclick = closeSheet;
  $('g_ok').onclick = function () {
    guard($('g_ok'), function () {
      return call('wlSave', {ma: c.ma, ten: $('g_ten').value, sdt: $('g_sdt').value, gt: $('g_gt').value, tuoi: $('g_tuoi').value, cao: $('g_cao').value, can0: $('g_c0').value, muc: $('g_muc').value, bd: $('g_bd') ? $('g_bd').value : '', ghichu: $('g_gc').value}).then(function (r) {
        closeSheet(); toast('Đã lưu hồ sơ.');
        if (S.view === 'gc') go('gc'); 
        wlDetail(r.ma);
      });
    });
  };
}
function wlDetail(ma) {
  call('wlGet', {ma: ma}).then(function (d) {
    var kq = d.reached ? '<div class="note ok">Chúc mừng, đã đạt cân mục tiêu.</div>' : d.du ? '<div class="note ok">Theo xu hướng ' + (d.tuan > 0 ? '+' : '') + d.tuan + ' kg/tuần, dự kiến đạt <b>' + esc(d.eta) + '</b>' + (d.conNgay > 0 ? ' (còn khoảng ' + d.conNgay + ' ngày)' : '') + '.</div>' : '<div class="note">' + esc(d.why) + '</div>';
    sheet('<div class="li"><div class="l"><h3>' + esc(d.ten) + '</h3><span class="mut">' + esc(d.info.gt) + ', ' + d.info.tuoi + ' tuổi, cao ' + d.info.cao + ' cm' + (d.bmi ? ' · BMI ' + d.bmi : '') + '</span></div><button class="btn soft sm" id="g_edit">Sửa</button></div>' +
      '<div class="kpis" style="margin-top:12px"><div class="kpi"><small>Hiện tại</small><b>' + d.cur + ' kg</b></div><div class="kpi g"><small>Đã giảm</small><b>' + d.mat + ' kg</b></div><div class="kpi a"><small>Mục tiêu</small><b>' + d.muc + ' kg</b></div><div class="kpi b"><small>Còn lại</small><b>' + d.conlai + ' kg</b></div></div>' +
      '<div class="pb" style="margin:0 0 10px"><i style="width:' + d.prog + '%"></i></div>' + kq + (d.nhanh ? '<div class="note">Tốc độ giảm hơi nhanh (trên 1% cân nặng mỗi tuần), nên theo dõi sức khỏe.</div>' : '') +
      '<div style="margin:10px 0">' + wlChart(d) + '<div class="mut" style="text-align:center">Đường liền: cân thực tế. Đường nét đứt xanh: dự đoán tới đích.</div></div>' +
      '<div class="card flat" style="margin:12px 0 0"><h3>Liệu trình</h3>' + (d.lt ? '<div class="li" style="margin-top:8px"><div class="l"><b>' + esc(d.lt.ten) + '</b><span class="mut">' + esc(d.lt.bd) + ' → ' + esc(d.lt.end) + ' (' + d.lt.days + ' ngày) · lần thứ ' + d.lt.lan + '</span></div><div class="r">' + ltTag(d.lt) + '</div></div>' + (d.lt.st !== 'con' ? '<div class="note">' + (d.lt.left < 0 ? 'Liệu trình đã hết. ' : 'Liệu trình sắp hết. ') + 'Nhắc khách dùng tiếp để giữ kết quả.</div>' + nhacBtns(d.sdt, nhacMsg(d.ten, d.lt.ten, d.lt.end, d.lt.left)) : '') : '<p class="mut" style="margin:6px 0 0">Chưa khai báo liệu trình. Nhập bên dưới để app nhắc khi sắp hết.</p>') +
      '<div class="row" style="margin-top:6px"><div><label>Tên liệu trình</label><input id="l_ten" value="' + esc(d.lt ? d.lt.ten : 'Liệu trình giảm cân') + '"></div><div><label>Số ngày dùng</label><input id="l_days" type="number" inputmode="numeric" value="' + (d.lt ? d.lt.days : 30) + '"></div></div><label>Ngày bắt đầu</label><input id="l_bd" type="date" value="' + today() + '"><button class="btn soft block" id="l_ok" style="margin-top:10px">' + (d.lt ? 'Gia hạn / bắt đầu liệu trình mới' : 'Lưu liệu trình') + '</button></div>' +
      '<h3 style="margin:14px 0 4px">Nhập số cân hôm nay</h3><div class="row"><div><label>Ngày</label><input id="w_ngay" type="date" value="' + today() + '"></div><div><label>Số cân (kg)</label><input id="w_can" type="number" inputmode="decimal" step="0.1"></div></div><label>Ghi chú</label><input id="w_gc"><button class="btn block" id="w_ok" style="margin-top:12px">Lưu số cân</button>' +
      '<h3 style="margin:18px 0 4px">Lịch sử cân</h3>' + (d.hist.length ? d.hist.map(function (h) { return '<div class="li" style="padding:8px 0;border-top:1px solid var(--line)"><div><b>' + h.w + ' kg</b> <span class="mut">' + esc(h.d) + (h.gc ? ' · ' + esc(h.gc) : '') + '</span></div><button class="btn sec sm" data-n="' + h.n + '" aria-label="Xóa">' + ic('x') + '</button></div>'; }).join('') : empty('doc', 'Chưa có số cân nào.')) +
      '<div class="row" style="margin-top:14px"><button class="btn sec" id="g_x">Đóng</button>' + (S.role === 'admin' ? '<button class="btn red" id="g_del">Xóa hồ sơ</button>' : '') + '</div>');
    $('g_x').onclick = closeSheet; $('g_edit').onclick = function () { wlForm(d); };
    bindCopy($('ovl'));
    $('l_ok').onclick = function () { guard($('l_ok'), function () { return call('wlCourse', {ma: ma, ten: $('l_ten').value, days: $('l_days').value, bd: $('l_bd').value}).then(function () { toast('Đã lưu liệu trình.'); wlDetail(ma); if (S.view === 'gc') V.gc(); }); }); };
    $('w_ok').onclick = function () {
      guard($('w_ok'), function () {
        return call('wlLog', {ma: ma, ngay: $('w_ngay').value, can: $('w_can').value, ghichu: $('w_gc').value}).then(function () { toast('Đã lưu số cân.'); wlDetail(ma); if (S.view === 'gc') V.gc(); });
      });
    };
    Array.prototype.forEach.call($('ovl').querySelectorAll('button[data-n]'), function (b) {
      b.onclick = function () { confirmBox('Xóa số cân này?', 'Xóa').then(function (ok) { if (!ok) return; call('wlDelLog', {ma: ma, n: b.getAttribute('data-n')}).then(function () { toast('Đã xóa.'); wlDetail(ma); }).catch(function (e) { toast(e.message, true); }); }); };
    });
    if ($('g_del')) $('g_del').onclick = function () { confirmBox('Xóa hồ sơ ' + d.ten + ' và toàn bộ số cân?', 'Xóa').then(function (ok) { if (!ok) return; call('wlDel', {ma: ma}).then(function () { closeSheet(); toast('Đã xóa hồ sơ.'); go('gc'); }).catch(function (e) { toast(e.message, true); }); }); };
  }).catch(function (e) { toast(e.message, true); });
}
function wlNews(g) {
  if (!g) return '';
  var rows = '';
  if (g.sap.length) rows += '<div class="nw">Sắp đạt đích: ' + g.sap.map(function (x) { return '<b>' + esc(x.ten) + '</b> (' + esc(x.eta) + ')'; }).join(', ') + '</div>';
  if (g.top.length) rows += '<div class="nw">Giảm nhiều nhất: ' + g.top.map(function (x) { return '<b>' + esc(x.ten) + '</b> −' + x.mat + ' kg'; }).join(', ') + '</div>';
  if (g.chua.length) rows += '<div class="nw">Cần nhắc cân: ' + g.chua.map(function (x) { return '<b>' + esc(x.ten) + '</b> (' + x.ago + ' ngày)'; }).join(', ') + '</div>';
  if (g.nhanh.length) rows += '<div class="nw">Giảm hơi nhanh, nên theo dõi: ' + g.nhanh.map(function (x) { return '<b>' + esc(x) + '</b>'; }).join(', ') + '</div>';
  return '<div class="pn" id="gcnews"><div class="ph"><h3>Bản tin giảm cân</h3><a href="#" id="gcgo">Xem tất cả ›</a></div>' +
    (g.tong ? '<div class="mini"><div><small>Khách theo dõi</small><b>' + g.tong + '</b></div><div><small>Tổng đã giảm</small><b class="gr">' + g.mat + ' kg</b></div><div><small>Đã đạt mục tiêu</small><b>' + g.dat + '</b></div><div><small>Trung bình</small><b>' + g.tb + ' kg</b></div></div>' + rows : '<p class="mut">Chưa có khách giảm cân. Vào mục Chăm sóc giảm cân để thêm khách đầu tiên.</p>') +
    '<div class="tip">Mẹo hôm nay: ' + esc(g.tip) + '</div></div>';
}
function taiNews(g) {
  if (!g || !g.tai || !g.tai.length) return '';
  return '<div class="pn warn" id="gctai"><div class="ph"><h3>Nhắc khách dùng tiếp liệu trình (' + g.taiN + ')</h3><a href="#" id="gcgo2">Xem tất cả ›</a></div>' + g.tai.map(function (r) {
    var lt = {left: r.left, st: r.left < 0 ? 'het' : 'sap'};
    return '<div class="rm"><div class="li"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + esc(r.lt) + ' · đến ' + esc(r.end) + '</span></div><div class="r">' + ltTag(lt) + '</div></div>' + nhacBtns(r.sdt, nhacMsg(r.ten, r.lt, r.end, r.left)) + '</div>';
  }).join('') + '</div>';
}
function shortN(n) { n = +n || 0; return n >= 1e6 ? (n / 1e6).toFixed(1).replace(/\.0$/, '') + 'tr' : n >= 1e3 ? Math.round(n / 1e3) + 'k' : n ? String(n) : ''; }
V.home = function () {
  return call('dash').then(function (d) {
    var mx = Math.max.apply(null, d.tuan.map(function (x) { return x.v; }).concat([1])), h = new Date().getHours();
    var hi = h < 11 ? 'Chào buổi sáng' : h < 14 ? 'Chào buổi trưa' : h < 18 ? 'Chào buổi chiều' : 'Chào buổi tối';
    var ds = new Date().toLocaleDateString('vi-VN', {weekday: 'long', day: 'numeric', month: 'long', year: 'numeric'});
    var dt = d.thang.truoc > 0 ? Math.round((d.thang.dt - d.thang.truoc) / d.thang.truoc * 100) : null;
    var tc = d.gc && d.gc.tai ? d.gc.taiN : 0, nc = d.gc && d.gc.chua ? d.gc.chua.length : 0;
    $('main').innerHTML =
      '<div class="hero2"><div class="hl"><small>' + esc(ds) + '</small><h2>' + hi + ', ' + esc(S.name) + '</h2><p>' + esc(S.cfg.ten || 'Quản lý kho') + '</p></div>' +
      '<div class="hr"><small>Doanh thu hôm nay</small><b>' + fmt(d.homnay.dt) + ' đ</b><span>' + d.homnay.phieu + ' phiếu bán</span></div></div>' +
      '<div class="qa"><button data-g="ban">' + ic('cart') + '<span>Bán hàng</span></button><button data-g="muon">' + ic('hand') + '<span>Cho mượn</span></button><button data-g="nhap">' + ic('in') + '<span>Nhập hàng</span></button><button data-g="gc">' + ic('heart') + '<span>Giảm cân</span>' + (tc + nc ? '<i>' + (tc + nc) + '</i>' : '') + '</button></div>' +
      '<div class="kp4"><div class="kp g"><small>Doanh thu tháng</small><b>' + fmt(d.thang.dt) + ' đ</b><span>' + d.thang.phieu + ' phiếu' + (dt === null ? '' : ' · <em class="' + (dt >= 0 ? 'up' : 'dn') + '">' + (dt >= 0 ? '▲ ' : '▼ ') + Math.abs(dt) + '%</em> so với tháng trước') + '</span></div>' +
      '<div class="kp"><small>Lợi nhuận tháng</small><b>' + fmt(d.thang.lai) + ' đ</b><span>' + fmt(d.thang.pv) + ' PV bán trong tháng</span></div>' +
      '<div class="kp b"><small>Giá trị tồn kho</small><b>' + fmt(d.ton.giatri) + ' đ</b><span>' + fmt(d.ton.sl) + ' sản phẩm trong kho</span></div>' +
      '<div class="kp a"><small>Đang cho mượn</small><b>' + fmt(d.muon.sl) + '</b><span>' + d.muon.phieu + ' phiếu chưa trả</span></div></div>' +
      taiNews(d.gc) +
      '<div class="row2"><div class="pn"><div class="ph"><h3>Doanh thu 7 ngày gần nhất</h3></div><div class="chart">' + d.tuan.map(function (x) { return '<div title="' + fmt(x.v) + ' đ"><span class="v">' + shortN(x.v) + '</span><i style="height:' + Math.max(3, Math.round(x.v / mx * 100)) + '%"></i>' + esc(x.d) + '</div>'; }).join('') + '</div></div>' +
      '<div class="pn"><div class="ph"><h3>Cần chú ý</h3><a href="#" id="kgo">Kho hàng ›</a></div>' + (d.canh.length ? d.canh.map(function (r) { return '<div class="li" style="padding:9px 0;border-bottom:1px solid var(--line)"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + esc(r.ma) + '</span></div><div class="r"><b>' + r.ton + '</b> <span class="tag ' + (r.ton <= 0 ? 'out' : 'low') + '">' + (r.ton <= 0 ? 'Hết hàng' : 'Sắp hết') + '</span></div></div>'; }).join('') : empty('box', 'Tồn kho ổn định, chưa có mặt hàng nào sắp hết.')) + '</div></div>' +
      '<div class="row2"><div class="pn"><div class="ph"><h3>Bán chạy trong tháng</h3></div>' + (d.thang.top.length ? d.thang.top.map(function (x, i) { return '<div class="li" style="padding:9px 0;border-bottom:1px solid var(--line)"><div class="l"><b><span class="rk">' + (i + 1) + '</span>' + esc(x.ten) + '</b></div><div class="r"><b>' + fmt(x.sl) + '</b> <span class="mut">đã bán</span></div></div>'; }).join('') : empty('cart', 'Chưa có đơn bán trong tháng này.')) + '</div>' + wlNews(d.gc) + '</div>';
    Array.prototype.forEach.call($('main').querySelectorAll('.qa button'), function (b) { b.onclick = function () { go(b.getAttribute('data-g')); }; });
    ['gcgo', 'gcgo2'].forEach(function (id) { if ($(id)) $(id).onclick = function (e) { e.preventDefault(); go('gc'); }; });
    if ($('kgo')) $('kgo').onclick = function (e) { e.preventDefault(); go('kho'); };
    bindCopy($('main'));
  });
};
/* ----- sản phẩm ----- */
V.sp = function () {
  return reload().then(function () {
    $('main').innerHTML = head('Sản phẩm', S.prods.length + ' mặt hàng', '<button class="btn" id="addp">' + ic('plus') + 'Thêm</button>') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm mã hoặc tên sản phẩm"></div><div id="pf"></div><div id="pl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase();
      var l = S.prods.filter(function (p) { return (p.ma + ' ' + p.ten).toLowerCase().indexOf(q) >= 0; });
      $('pl').innerHTML = l.map(function (p) {
        return '<div class="card click li" data-ma="' + esc(p.ma) + '" style="margin:0"><div class="l"><b>' + esc(p.ten) + '</b><span class="mut">' + esc(p.ma) + (p.nhom ? ' · ' + esc(p.nhom) : '') + '</span></div><div class="r"><b>' + fmt(p.le) + ' đ</b><div class="mut">KHTT ' + fmt(p.khtt) + ' · NPP ' + fmt(p.npp) + '</div><div class="mut">' + p.pv + ' PV</div></div></div>';
      }).join('') || '';
      if (!l.length) $('pl').innerHTML = '<div style="grid-column:1/-1">' + empty('tag', 'Không có sản phẩm phù hợp.') + '</div>';
      Array.prototype.forEach.call($('pl').querySelectorAll('.card'), function (c) { c.onclick = function () { form(prodOf(c.getAttribute('data-ma'))); }; });
    }
    function form(p) {
      p = p || {ma: '', ten: '', nhom: '', dvt: '', npp: '', khtt: '', le: '', pv: ''};
      var edit = !!p.ma;
      sheet('<h3>' + (edit ? 'Sửa sản phẩm' : 'Thêm sản phẩm') + '</h3><div class="row"><div><label>Mã</label><input id="a_ma" value="' + esc(p.ma) + '" ' + (edit ? 'readonly' : '') + '></div><div><label>Tên</label><input id="a_ten" value="' + esc(p.ten) + '"></div><div><label>Nhóm</label><input id="a_nhom" value="' + esc(p.nhom) + '"></div><div><label>Đơn vị tính</label><input id="a_dvt" value="' + esc(p.dvt) + '"></div><div><label>PV</label><input id="a_pv" type="number" value="' + esc(p.pv) + '"></div><div><label>Giá NPP (giá nhập)</label><input id="a_npp" type="number" value="' + esc(p.npp) + '"></div><div><label>Giá KHTT</label><input id="a_khtt" type="number" value="' + esc(p.khtt) + '"></div><div><label>Giá lẻ</label><input id="a_le" type="number" value="' + esc(p.le) + '"></div></div><div class="row" style="margin-top:16px"><button class="btn sec" id="a_x">Đóng</button><button class="btn" id="a_save">Lưu</button></div>');
      $('a_x').onclick = closeSheet;
      $('a_save').onclick = function () {
        guard($('a_save'), function () {
          return call('saveProduct', {ma: $('a_ma').value, ten: $('a_ten').value, nhom: $('a_nhom').value, dvt: $('a_dvt').value, npp: $('a_npp').value, khtt: $('a_khtt').value, le: $('a_le').value, pv: $('a_pv').value}).then(reload).then(function () { closeSheet(); toast('Đã lưu sản phẩm.'); draw(); });
        });
      };
    }
    $('q').oninput = draw; $('addp').onclick = function () { form(null); }; draw();
  });
};
/* ----- kho ----- */
V.kho = function () {
  return call('stock').then(function (rows) {
    var tong = rows.reduce(function (a, r) { return a + r.giatri; }, 0), muon = rows.reduce(function (a, r) { return a + r.muon; }, 0);
    $('main').innerHTML = head('Kho hàng', 'Số tồn đã trừ hàng đang cho mượn', '<button class="btn" id="kk">' + ic('box') + 'Kiểm kho</button>') +
      '<div class="kpis"><div class="kpi b"><small>Giá trị tồn (giá NPP)</small><b>' + fmt(tong) + ' đ</b></div><div class="kpi a"><small>Đang cho mượn</small><b>' + fmt(muon) + '</b></div></div>' +
      '<div class="bar"><div class="search">' + ic('search') + '<input id="q" placeholder="Tìm sản phẩm trong kho"></div><select id="fs" style="width:auto"><option value="">Tất cả</option><option value="low">Sắp hết / hết</option></select></div><div id="kl" class="grid"></div>';
    function st(r) { return r.ton <= 0 ? 'out' : /Sắp/i.test(r.tt) ? 'low' : 'ok'; }
    function draw() {
      var q = $('q').value.toLowerCase(), f = $('fs').value;
      var l = rows.filter(function (r) { return (r.ma + ' ' + r.ten).toLowerCase().indexOf(q) >= 0 && (!f || st(r) !== 'ok'); });
      $('kl').innerHTML = l.map(function (r) {
        return '<div class="card li" style="margin:0"><div class="l"><b>' + esc(r.ten) + '</b><span class="mut">' + esc(r.ma) + ' · nhập ' + r.nhap + ' · bán ' + r.ban + (r.muon ? ' · mượn ' + r.muon : '') + '</span></div><div class="r"><div style="font-size:22px;font-weight:750">' + r.ton + '</div><span class="tag ' + st(r) + '">' + esc(r.ton <= 0 ? 'Hết hàng' : r.tt) + '</span></div></div>';
      }).join('');
      if (!l.length) $('kl').innerHTML = '<div style="grid-column:1/-1">' + empty('box', 'Không có sản phẩm phù hợp.') + '</div>';
    }
    $('q').oninput = draw; $('fs').onchange = draw; draw();
    $('kk').onclick = function () {
      sheet('<h3>Kiểm kho</h3><p class="mut" style="margin:0 0 10px">Nhập số đếm thực tế ở những mặt hàng cần chỉnh. Ô để trống thì giữ nguyên.</p><div class="search" style="margin-bottom:10px">' + ic('search') + '<input id="kq" placeholder="Tìm sản phẩm"></div><div id="kcl" style="max-height:50vh;overflow:auto;display:grid;gap:8px">' + rows.map(function (r) {
        return '<div class="kcr" data-k="' + esc((r.ma + ' ' + r.ten).toLowerCase()) + '" style="display:flex;align-items:center;gap:10px;justify-content:space-between"><div class="l" style="min-width:0"><b>' + esc(r.ten) + '</b><div class="mut">' + esc(r.ma) + ' · hệ thống: ' + r.ton + '</div></div><div style="text-align:right;width:110px;flex:none"><input class="kc" type="number" min="0" inputmode="numeric" placeholder="Thực tế" data-ma="' + esc(r.ma) + '" data-ton="' + r.ton + '" style="text-align:right"><div class="mut kd" style="min-height:16px"></div></div></div>';
      }).join('') + '</div><label style="margin-top:12px">Ghi chú (tùy chọn)</label><input id="kn" placeholder="VD: kiểm kho cuối tháng"><div class="row" style="margin-top:16px"><button class="btn sec" id="kx">Đóng</button><button class="btn" id="ks">Lưu kiểm kho</button></div>');
      $('kx').onclick = closeSheet;
      $('kq').oninput = function () { var q = $('kq').value.toLowerCase(); Array.prototype.forEach.call(document.querySelectorAll('.kcr'), function (e) { e.style.display = e.getAttribute('data-k').indexOf(q) >= 0 ? 'flex' : 'none'; }); };
      Array.prototype.forEach.call(document.querySelectorAll('.kc'), function (i) {
        i.oninput = function () {
          var d = i.parentNode.querySelector('.kd');
          if (i.value === '') { d.textContent = ''; return; }
          var df = Number(i.value) - Number(i.getAttribute('data-ton'));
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
        if (!n) { toast('Số thực tế đều khớp với hệ thống, không cần chỉnh.'); return; }
        guard($('ks'), function () {
          return call('stockCount', {items: items, ghichu: $('kn').value}).then(function (r) { closeSheet(); toast('Đã cập nhật ' + r.so + ' mặt hàng.'); return V.kho(); });
        });
      };
    };
  });
};
/* ----- khách hàng ----- */
V.kh = function () {
  return reload().then(function () {
    $('main').innerHTML = head('Khách hàng', S.cust.length + ' khách', '<button class="btn" id="addc">' + ic('plus') + 'Thêm</button>') + '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm tên hoặc số điện thoại"></div><div id="cl" class="grid"></div>';
    function draw() {
      var q = $('q').value.toLowerCase(), l = S.cust.filter(function (c) { return (c.ten + ' ' + c.sdt).toLowerCase().indexOf(q) >= 0; });
      $('cl').innerHTML = l.map(function (c) {
        return '<div class="card click li" data-t="' + esc(c.ten) + '" style="margin:0"><div class="l"><b>' + esc(c.ten) + '</b><span class="mut">' + esc(c.sdt || 'Chưa có số điện thoại') + '</span></div><div class="r"><b>' + fmt(c.tong) + ' đ</b><div class="mut">' + c.phieu + ' phiếu</div></div></div>';
      }).join('');
      if (!l.length) $('cl').innerHTML = '<div style="grid-column:1/-1">' + empty('users', 'Chưa có khách hàng. Khách mới tự được thêm khi lưu phiếu bán.') + '</div>';
      Array.prototype.forEach.call($('cl').querySelectorAll('.card'), function (c) { c.onclick = function () { detail(c.getAttribute('data-t')); }; });
    }
    function form(c) {
      c = c || {ten: '', sdt: '', diachi: '', ghichu: ''}; var edit = !!c.ten;
      sheet('<h3>' + (edit ? 'Sửa khách hàng' : 'Thêm khách hàng') + '</h3><label>Tên khách hàng</label><input id="c_ten" value="' + esc(c.ten) + '"><label>Điện thoại</label><input id="c_sdt" inputmode="tel" value="' + esc(c.sdt) + '"><label>Địa chỉ</label><input id="c_dc" value="' + esc(c.diachi) + '"><label>Ghi chú</label><input id="c_gc" value="' + esc(c.ghichu) + '"><div class="row" style="margin-top:16px"><button class="btn sec" id="c_x">Đóng</button><button class="btn" id="c_save">Lưu</button></div>');
      $('c_x').onclick = closeSheet;
      $('c_save').onclick = function () {
        guard($('c_save'), function () {
          return call('saveCust', {goc: c.ten, ten: $('c_ten').value, sdt: $('c_sdt').value, diachi: $('c_dc').value, ghichu: $('c_gc').value}).then(reload).then(function () { closeSheet(); toast('Đã lưu khách hàng.'); draw(); });
        });
      };
    }
    function detail(t) {
      var c = S.cust.filter(function (x) { return x.ten === t; })[0];
      call('custHistory', {ten: t}).then(function (h) {
        sheet('<div class="li"><div class="l"><h3>' + esc(c.ten) + '</h3><span class="mut">' + esc(c.sdt) + ' ' + esc(c.diachi) + '</span></div><button class="btn soft sm" id="c_edit">Sửa</button></div><h3 style="margin:18px 0 6px">Lịch sử mua · ' + fmt(c.tong) + ' đ</h3>' +
          (h.length ? h.map(function (x) { return '<div class="li" style="padding:10px 0;border-top:1px solid var(--line)"><div><b>' + esc(x.id) + '</b> <span class="mut">' + esc(x.ngay) + '</span></div><a href="#" data-id="' + esc(x.id) + '" style="color:var(--p);font-weight:650;text-decoration:none">' + fmt(x.tong) + ' đ ›</a></div>'; }).join('') : empty('doc', 'Chưa có phiếu bán.')) + '<button class="btn sec block" id="c_x" style="margin-top:14px">Đóng</button>');
        $('c_x').onclick = closeSheet; $('c_edit').onclick = function () { form(c); };
        Array.prototype.forEach.call($('ovl').querySelectorAll('a[data-id]'), function (a) { a.onclick = function (e) { e.preventDefault(); closeSheet(); go('hd', {loai: 'ban', id: a.getAttribute('data-id')}); }; });
      }).catch(function (e) { toast(e.message, true); });
    }
    $('q').oninput = draw; $('addc').onclick = function () { form(null); }; draw();
  });
};
/* ----- bán hàng ----- */
V.ban = function () {
  S.mode = '';
  return reload().then(function () {
    $('main').innerHTML = dl() + head('Bán hàng', 'Lập phiếu bán và in hóa đơn. Bỏ trống giá thì lấy theo bảng giá của loại giá đã chọn.') + '<div class="card"><div class="row"><div><label>Ngày bán</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Khách hàng</label><input id="f_khach" list="dlc" placeholder="Chọn hoặc gõ tên khách mới"></div><div><label>Loại giá</label><select id="f_loai"><option value="Lẻ">Giá lẻ</option><option value="KHTT">Giá KHTT</option><option value="NPP">Giá NPP</option></select></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:12px">Mặt hàng</h3><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button><label>Ghi chú</label><input id="f_gc"><div class="tot"><span>Tạm tính</span><b id="tong">0 đ</b></div><button id="save" class="btn block">Lưu phiếu bán &amp; xem hóa đơn</button></div>';
    var box = $('lines'); addLine(box, true); addLine(box, true);
    $('addl').onclick = function () { addLine(box, true); };
    $('f_loai').onchange = sum;
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('sale', {ngay: $('f_ngay').value, khach: $('f_khach').value, loai: $('f_loai').value, ghichu: $('f_gc').value, items: readLines(box)}).then(function (r) { toast('Đã lưu phiếu ' + r.id); return reload().then(function () { go('hd', {loai: 'ban', id: r.id}); }); });
      });
    };
  });
};
/* ----- cho mượn ----- */
V.muon = function () {
  return reload().then(function () {
    $('main').innerHTML = dl() + head('Cho mượn', 'Hàng cho mượn trừ khỏi tồn kho, không tính doanh thu và lợi nhuận') + '<div class="card"><div class="row"><div><label>Ngày mượn</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Người mượn</label><input id="f_nguoi" list="dlc" placeholder="Tên người mượn"></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:12px">Mặt hàng</h3><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button><label>Ghi chú</label><input id="f_gc"><button id="save" class="btn block" style="margin-top:16px">Lưu phiếu mượn &amp; xem phiếu</button></div>';
    var box = $('lines'); addLine(box, false); addLine(box, false);
    $('addl').onclick = function () { addLine(box, false); };
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('loan', {ngay: $('f_ngay').value, nguoi: $('f_nguoi').value, ghichu: $('f_gc').value, items: readLines(box)}).then(function (r) { toast('Đã lưu phiếu ' + r.id); go('hd', {loai: 'muon', id: r.id}); });
      });
    };
  });
};
/* ----- nhập hàng ----- */
V.nhap = function () {
  S.mode = 'nhap';
  return reload().then(function () {
    $('main').innerHTML = dl() + head('Nhập hàng', 'Giá nhập tự lấy theo giá NPP của sản phẩm. Chỉ điền ô giá khi lần nhập này có giá khác.') + '<div class="card"><div class="row"><div><label>Ngày nhập</label><input id="f_ngay" type="date" value="' + today() + '"></div><div><label>Ghi chú</label><input id="f_gc"></div></div></div>' +
      '<div class="card"><h3 style="margin-bottom:12px">Mặt hàng</h3><div id="lines"></div><button class="btn soft sm" id="addl" type="button">' + ic('plus') + 'Thêm dòng</button><button id="save" class="btn block" style="margin-top:16px">Lưu phiếu nhập</button></div>';
    var box = $('lines'); addLine(box, true, 'Giá NPP'); addLine(box, true, 'Giá NPP');
    $('addl').onclick = function () { addLine(box, true, 'Giá NPP'); };
    $('save').onclick = function () {
      guard($('save'), function () {
        return call('purchase', {ngay: $('f_ngay').value, ghichu: $('f_gc').value, items: readLines(box)}).then(function (r) { toast('Đã nhập ' + r.so + ' dòng hàng.'); go('kho'); });
      });
    };
  });
};
/* ----- trả hàng ----- */
V.tra = function () {
  return call('openLoans').then(function (ls) {
    if (!ls.length) { $('main').innerHTML = head('Trả hàng') + '<div class="card">' + empty('ret', 'Không có phiếu nào đang cho mượn.') + '</div>'; return; }
    $('main').innerHTML = head('Trả hàng', ls.length + ' phiếu đang mượn') + '<div class="card" style="max-width:260px"><label style="margin-top:0">Ngày trả</label><input id="f_ngay" type="date" value="' + today() + '"></div><div id="tl" class="grid"></div>';
    $('tl').innerHTML = ls.map(function (l) {
      return '<div class="card" data-p="' + esc(l.phieu) + '" style="margin:0"><div class="li"><div class="l"><b>' + esc(l.phieu) + ' · ' + esc(l.nguoi) + '</b><span class="mut">Mượn ngày ' + esc(l.ngay) + '</span></div></div>' +
        l.items.map(function (i) { return '<div class="li" style="margin-top:12px"><div class="l"><b>' + esc(i.ten) + '</b><span class="mut">mượn ' + i.muon + ' · còn ' + i.con + '</span></div><input type="number" style="width:92px" min="0" max="' + i.con + '" step="any" data-ma="' + esc(i.ma) + '" data-con="' + i.con + '" placeholder="Trả"></div>'; }).join('') +
        '<div class="row" style="margin-top:14px"><button class="btn sec sm all">Trả hết</button><button class="btn sm ok">Ghi nhận trả</button></div></div>';
    }).join('');
    Array.prototype.forEach.call($('tl').querySelectorAll('.card'), function (c) {
      c.querySelector('.all').onclick = function () { Array.prototype.forEach.call(c.querySelectorAll('input'), function (i) { i.value = i.getAttribute('data-con'); }); };
      c.querySelector('.ok').onclick = function () {
        var items = Array.prototype.map.call(c.querySelectorAll('input'), function (i) { return {ma: i.getAttribute('data-ma'), sl: i.value}; });
        guard(c.querySelector('.ok'), function () {
          return call('returnLoan', {ngay: $('f_ngay').value, phieu: c.getAttribute('data-p'), items: items}).then(function (r) { toast('Đã ghi nhận trả hàng.'); go('hd', {loai: 'tra', id: r.id}); });
        });
      };
    });
  });
};
/* ----- hóa đơn / phiếu ----- */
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
  var c = d.cfg || {}, ti = d.loai === 'ban' ? 'HÓA ĐƠN BÁN HÀNG' : d.loai === 'muon' ? 'PHIẾU XUẤT CHO MƯỢN HÀNG' : 'PHIẾU TRẢ HÀNG';
  var h = '<div class="doc"><div class="hd"><div><b style="font-size:20px">' + esc(c.ten || 'NHÀ PHÂN PHỐI') + '</b><div>Địa chỉ: ' + esc(c.diachi || '....') + '</div><div>SĐT: ' + esc(c.sdt || '....') + '</div></div><div style="border:1px solid #999;width:100px;height:80px;display:flex;align-items:center;justify-content:center;color:#999;font:12px sans-serif;text-align:center;flex:none">QR thanh toán</div></div><h1>' + ti + '</h1><div style="text-align:center">' +
    (d.loai === 'tra' ? 'Ngày trả: ' + esc(d.ngaytra || '..........') + ' &nbsp; Phiếu mượn số: ' + esc(d.id) : 'Ngày ' + esc(d.ngay) + ' &nbsp; ' + (d.loai === 'ban' ? 'Số HĐ: ' : 'Số phiếu: ') + esc(d.id)) + '</div>';
  h += '<p><b>' + (d.loai === 'ban' ? 'Khách hàng: ' : d.loai === 'muon' ? 'Người mượn: ' : 'Người trả: ') + esc(d.ten) + '</b>' + (d.kh && d.kh.sdt ? '<br>Liên hệ: ' + esc(d.kh.sdt) : '') + (d.kh && d.kh.diachi ? '<br>Địa chỉ: ' + esc(d.kh.diachi) : '') + '<br>Ghi chú: ' + esc(d.ghichu || '') + '</p>';
  if (d.loai === 'ban') {
    h += '<table><tr><th>STT</th><th>Tên hàng hóa</th><th>ĐVT</th><th class="n">Số lượng</th><th class="n">Đơn giá</th><th class="n">Thành tiền</th></tr>' +
      d.items.map(function (i, k) { return '<tr><td>' + (k + 1) + '</td><td>' + esc(i.ten) + '</td><td>' + esc(i.dvt) + '</td><td class="n">' + i.sl + '</td><td class="n">' + fmt(i.gia) + '</td><td class="n">' + fmt(i.tt) + '</td></tr>'; }).join('') +
      '<tr><td colspan="5"><b>Tổng tiền hàng</b></td><td class="n"><b>' + fmt(d.tong) + '</b></td></tr><tr><td colspan="6"><b>Bằng chữ:</b> ' + docSo(d.tong) + '</td></tr></table><p>Thanh toán: ' + esc(c.tt || '....') + '</p>';
  } else if (d.loai === 'muon') {
    h += '<table><tr><th>STT</th><th>Tên hàng hóa</th><th>ĐVT</th><th class="n">Số lượng</th></tr>' + d.items.map(function (i, k) { return '<tr><td>' + (k + 1) + '</td><td>' + esc(i.ten) + '</td><td>' + esc(i.dvt) + '</td><td class="n">' + i.sl + '</td></tr>'; }).join('') + '</table><p><i>Hàng cho mượn, sẽ hoàn trả về kho. Không tính doanh thu.</i></p>';
  } else {
    var con = 0; d.items.forEach(function (i) { con += i.con; });
    h += '<table><tr><th>STT</th><th>Tên hàng hóa</th><th>ĐVT</th><th class="n">Đã mượn</th><th class="n">Đã trả</th><th class="n">Còn mượn</th></tr>' + d.items.map(function (i, k) { return '<tr><td>' + (k + 1) + '</td><td>' + esc(i.ten) + '</td><td>' + esc(i.dvt) + '</td><td class="n">' + i.sl + '</td><td class="n">' + i.tra + '</td><td class="n">' + i.con + '</td></tr>'; }).join('') + '</table><p><i>' + (con <= 0 ? 'Đã trả đủ.' : 'Còn ' + con + ' chưa trả.') + ' Hàng trả được nhập lại vào kho.</i></p>';
  }
  var s1 = d.loai === 'ban' ? ['Người nhận hàng', 'Người bán'] : d.loai === 'muon' ? ['Người mượn', 'Người giao hàng'] : ['Người trả hàng', 'Người nhận hàng'];
  return h + '<div class="sig"><div><b>' + s1[0] + '</b><br><i>(Ký, họ tên)</i></div><div><b>' + s1[1] + '</b><br><i>(Ký, họ tên)</i></div></div></div>';
}
/* ----- ảnh hóa đơn / phiếu để gửi khách ----- */
function paintDoc(x, d, W) {
  var P = 36, IW = W - 2 * P, F = '"Times New Roman",Times,serif', y = P, c = d.cfg || {};
  function font(sz, b) { x.font = (b ? 'bold ' : '') + sz + 'px ' + F; }
  function wrap(t, mw) {
    var out = [];
    String(t == null ? '' : t).split('\n').forEach(function (p) {
      var cur = '';
      p.split(' ').forEach(function (w) { var tr = cur ? cur + ' ' + w : w; if (x.measureText(tr).width > mw && cur) { out.push(cur); cur = w; } else cur = tr; });
      out.push(cur);
    });
    return out;
  }
  function text(t, px, py, al, col) { x.textAlign = al || 'left'; x.fillStyle = col || '#000'; x.fillText(t, px, py); }
  function para(t, sz, b, lh, al) { font(sz, b); wrap(t, IW).forEach(function (l) { y += lh; text(l, al === 'center' ? W / 2 : P, y, al || 'left'); }); }
  var loai = d.loai, ti = loai === 'ban' ? 'HÓA ĐƠN BÁN HÀNG' : loai === 'muon' ? 'PHIẾU XUẤT CHO MƯỢN HÀNG' : 'PHIẾU TRẢ HÀNG';
  x.fillStyle = '#fff'; x.fillRect(0, 0, W, 4000);
  para(c.ten || 'NHÀ PHÂN PHỐI', 22, true, 28);
  if (c.diachi) para('Địa chỉ: ' + c.diachi, 17, false, 24);
  if (c.sdt) para('ĐT: ' + c.sdt, 17, false, 24);
  y += 10; x.fillStyle = '#000'; x.fillRect(P, y, IW, 2);
  y += 12; para(ti, 28, true, 38, 'center');
  para(loai === 'tra' ? 'Ngày trả: ' + (d.ngaytra || '..........') + '    Phiếu mượn số: ' + d.id : 'Ngày ' + d.ngay + '    ' + (loai === 'ban' ? 'Số HĐ: ' : 'Số phiếu: ') + d.id, 17, false, 28, 'center');
  y += 8; para((loai === 'ban' ? 'Khách hàng: ' : loai === 'muon' ? 'Người mượn: ' : 'Người trả: ') + d.ten, 18, true, 28);
  if (d.kh && d.kh.sdt) para('Điện thoại: ' + d.kh.sdt, 17, false, 24);
  if (d.kh && d.kh.diachi) para('Địa chỉ: ' + d.kh.diachi, 17, false, 24);
  if (d.ghichu) para('Ghi chú: ' + d.ghichu, 16, false, 24);
  y += 14;
  var heads, cols, al, rows;
  if (loai === 'ban') { heads = ['STT', 'Tên hàng hóa', 'ĐVT', 'SL', 'Đơn giá', 'Thành tiền']; cols = [42, 260, 64, 60, 140]; al = ['c', 'l', 'c', 'r', 'r', 'r']; rows = d.items.map(function (i, k) { return [String(k + 1), i.ten, i.dvt, String(i.sl), fmt(i.gia), fmt(i.tt)]; }); }
  else if (loai === 'muon') { heads = ['STT', 'Tên hàng hóa', 'ĐVT', 'Số lượng']; cols = [50, 380, 90]; al = ['c', 'l', 'c', 'r']; rows = d.items.map(function (i, k) { return [String(k + 1), i.ten, i.dvt, String(i.sl)]; }); }
  else { heads = ['STT', 'Tên hàng hóa', 'ĐVT', 'Đã mượn', 'Đã trả', 'Còn mượn']; cols = [42, 260, 64, 80, 80]; al = ['c', 'l', 'c', 'r', 'r', 'r']; rows = d.items.map(function (i, k) { return [String(k + 1), i.ten, i.dvt, String(i.sl), String(i.tra), String(i.con)]; }); }
  var used = 0; cols.forEach(function (w) { used += w; }); cols.push(IW - used);
  var xs = [P]; cols.forEach(function (w, i) { xs.push(xs[i] + w); });
  function box(h, fill, nodiv) {
    if (fill) { x.fillStyle = fill; x.fillRect(P, y, IW, h); }
    x.strokeStyle = '#000'; x.lineWidth = 1; x.strokeRect(P + .5, y + .5, IW - 1, h - 1);
    if (!nodiv) xs.slice(1, -1).forEach(function (px) { x.beginPath(); x.moveTo(px + .5, y); x.lineTo(px + .5, y + h); x.stroke(); });
  }
  function cell(i, t, a, b, dy) { font(16, b); var px = a === 'r' ? xs[i + 1] - 8 : a === 'c' ? (xs[i] + xs[i + 1]) / 2 : xs[i] + 8; text(t, px, y + 25 + (dy || 0), a === 'r' ? 'right' : a === 'c' ? 'center' : 'left'); }
  box(36, '#f1f1f1'); heads.forEach(function (h, i) { cell(i, h, al[i] === 'l' ? 'l' : al[i] === 'c' ? 'c' : 'r', true); }); y += 36;
  rows.forEach(function (r) {
    font(16, false); var nm = wrap(r[1], cols[1] - 16), h = Math.max(36, nm.length * 22 + 14);
    box(h); r.forEach(function (t, i) { if (i !== 1) cell(i, t, al[i]); });
    font(16, false); nm.forEach(function (l, j) { text(l, xs[1] + 8, y + 25 + j * 22, 'left'); }); y += h;
  });
  if (loai === 'ban') {
    var last = xs.length - 2;
    box(36, null, true); x.beginPath(); x.moveTo(xs[last] + .5, y); x.lineTo(xs[last] + .5, y + 36); x.stroke();
    font(16, true); text('Tổng tiền hàng', xs[0] + 8, y + 25, 'left'); text(fmt(d.tong), xs[last + 1] - 8, y + 25, 'right'); y += 36;
    font(16, true); var bc = wrap('Bằng chữ: ' + docSo(d.tong), IW - 16), bh = bc.length * 22 + 14;
    box(bh, null, true); bc.forEach(function (l, j) { text(l, P + 8, y + 25 + j * 22, 'left'); }); y += bh;
    y += 6; if (c.tt) para('Thanh toán chuyển khoản: ' + c.tt, 17, false, 26);
    y += 10; para('Cảm ơn quý khách!', 18, true, 30, 'center');
  } else if (loai === 'muon') {
    y += 6; font(16, false); para('Hàng cho mượn, sẽ hoàn trả về kho. Không tính doanh thu.', 16, false, 26);
  }
  return y + P;
}
function docCanvas(d) {
  var W = 800, sc = document.createElement('canvas').getContext('2d'), h = paintDoc(sc, d, W);
  var c = document.createElement('canvas'), S = 2; c.width = W * S; c.height = h * S;
  var x = c.getContext('2d'); x.scale(S, S); paintDoc(x, d, W);
  return c;
}
function shareDoc(d) {
  var c = docCanvas(d), url = c.toDataURL('image/png'), fn = d.id + ' - ' + String(d.ten || '').replace(/[^\w\u00C0-\u1EF9 ]/g, '').trim() + '.png';
  sheet('<h3>Ảnh phiếu ' + esc(d.id) + '</h3><p class="mut" style="margin:0 0 10px">Gửi cho khách qua Zalo, Messenger... Trên điện thoại bấm "Chia sẻ"; trên máy tính bấm "Tải ảnh" hoặc "Sao chép ảnh" rồi dán vào khung chat.</p><div style="max-height:46vh;overflow:auto;border:1px solid var(--line);border-radius:10px"><img id="si" src="' + url + '" style="width:100%;display:block"></div><div class="row" style="margin-top:14px"><button class="btn" id="s_sh">Chia sẻ</button><button class="btn soft" id="s_dl">Tải ảnh</button><button class="btn soft" id="s_cp">Sao chép ảnh</button><button class="btn sec" id="s_x">Đóng</button></div>');
  $('s_x').onclick = closeSheet;
  function blob() { return new Promise(function (ok) { c.toBlob(ok, 'image/png'); }); }
  $('s_dl').onclick = function () { var a = document.createElement('a'); a.href = url; a.download = fn; document.body.appendChild(a); a.click(); a.remove(); toast('Đã tải ảnh về máy.'); };
  $('s_sh').onclick = function () {
    blob().then(function (b) {
      var f = new File([b], fn, {type: 'image/png'});
      if (navigator.canShare && navigator.canShare({files: [f]})) return navigator.share({files: [f], title: d.id}).catch(function (e) { if (e && e.name !== 'AbortError') toast('Không chia sẻ được, hãy bấm "Tải ảnh".', true); });
      toast('Thiết bị này không hỗ trợ chia sẻ trực tiếp. Hãy bấm "Tải ảnh" hoặc "Sao chép ảnh".', true);
    });
  };
  $('s_cp').onclick = function () {
    blob().then(function (b) { return navigator.clipboard.write([new ClipboardItem({'image/png': b})]); }).then(function () { toast('Đã sao chép ảnh, dán vào khung chat.'); }).catch(function () { toast('Không sao chép được, hãy bấm "Tải ảnh".', true); });
  };
}
V.hd = function (arg) {
  arg = arg || {loai: 'ban'};
  var loai = arg.loai || 'ban';
  var tabs = '<div class="noprint" style="display:flex;gap:8px;margin-bottom:16px;flex-wrap:wrap">' + [['ban', 'Hóa đơn bán'], ['muon', 'Phiếu mượn'], ['tra', 'Phiếu trả']].map(function (t) { return '<button class="btn sm ' + (loai === t[0] ? '' : 'sec') + '" data-l="' + t[0] + '">' + t[1] + '</button>'; }).join('') + '</div>';
  function bind() { Array.prototype.forEach.call($('main').querySelectorAll('button[data-l]'), function (b) { b.onclick = function () { go('hd', {loai: b.getAttribute('data-l')}); }; }); }
  if (arg.id) {
    return call('getDoc', {loai: loai, id: arg.id}).then(function (d) {
      $('main').innerHTML = '<div class="noprint">' + tabs + '<div style="display:flex;gap:10px;margin-bottom:14px;flex-wrap:wrap"><button class="btn" id="pr">' + ic('print') + 'In / Lưu PDF</button><button class="btn soft" id="shi">' + ic('send') + 'Gửi ảnh</button><button class="btn sec" id="bk">' + ic('back') + 'Danh sách</button></div></div>' + docHTML(d);
      bind(); $('pr').onclick = function () { window.print(); }; $('shi').onclick = function () { shareDoc(d); }; $('bk').onclick = function () { go('hd', {loai: loai}); };
    });
  }
  return call('listDocs', {loai: loai === 'ban' ? 'ban' : 'muon'}).then(function (ls) {
    $('main').innerHTML = head('Hóa đơn / Phiếu', 'Chọn phiếu để xem, in hoặc lưu PDF') + tabs + '<div class="grid">' + (ls.map(function (x) {
      return '<div class="card click li" data-id="' + esc(x.id) + '" style="margin:0"><div class="l"><b>' + esc(x.id) + '</b><span class="mut">' + esc(x.ngay) + ' · ' + esc(x.ten) + '</span></div><div class="r">' + (loai === 'ban' ? '<b>' + fmt(x.tong) + ' đ</b>' : (x.con > 0 ? '<span class="tag low">còn ' + x.con + '</span>' : '<span class="tag ok">đã trả đủ</span>')) + '</div></div>';
    }).join('') || '<div style="grid-column:1/-1">' + empty('doc', 'Chưa có phiếu nào.') + '</div>') + '</div>';
    bind();
    Array.prototype.forEach.call($('main').querySelectorAll('.card[data-id]'), function (c) { c.onclick = function () { go('hd', {loai: loai, id: c.getAttribute('data-id')}); }; });
  });
};
/* ----- lịch sử hoạt động ----- */
var LS_K = {ban: ['Bán hàng', 'cart', 'g'], nhap: ['Nhập hàng', 'in', 'b'], muon: ['Cho mượn', 'hand', 'a'], tra: ['Trả hàng', 'ret', 'a'], kiem: ['Kiểm kho', 'box', 'p'], can: ['Giảm cân', 'heart', 'r']};
function dayLabel(d) {
  var t = new Date(), p = function (n) { return ('0' + n).slice(-2); }, f = function (x) { return p(x.getDate()) + '/' + p(x.getMonth() + 1) + '/' + x.getFullYear(); };
  var y = new Date(t.getTime() - 86400000);
  return String(d).slice(0, 10) === f(t) ? 'Hôm nay · ' + d : String(d).slice(0, 10) === f(y) ? 'Hôm qua · ' + d : d;
}
V.ls = function () {
  return call('history').then(function (list) {
    var fl = 'all';
    var cnt = {all: list.length}; list.forEach(function (x) { cnt[x.k] = (cnt[x.k] || 0) + 1; });
    $('main').innerHTML = head('Lịch sử', 'Toàn bộ hoạt động gần đây: bán hàng, nhập hàng, cho mượn, trả hàng, kiểm kho, giảm cân') +
      '<div class="chips" id="lf"><button class="on" data-f="all">Tất cả (' + cnt.all + ')</button>' + Object.keys(LS_K).map(function (k) { return '<button data-f="' + k + '">' + LS_K[k][0] + ' (' + (cnt[k] || 0) + ')</button>'; }).join('') + '</div>' +
      '<div class="search" style="margin-bottom:14px">' + ic('search') + '<input id="q" placeholder="Tìm theo tên khách, số phiếu, sản phẩm"></div><div id="ll"></div>';
    function draw() {
      var q = norm($('q').value), l = list.filter(function (x) { return (fl === 'all' || x.k === fl) && (!q || norm(x.t + ' ' + x.who + ' ' + x.lines.join(' ')).indexOf(q) >= 0); }), last = '', h = '';
      l.forEach(function (x, i) {
        if (x.d !== last) { last = x.d; h += '<div class="dh">' + esc(dayLabel(x.d)) + '</div>'; }
        var K = LS_K[x.k];
        h += '<div class="card click lsi" data-i="' + i + '" style="margin:0 0 8px"><div class="li"><div class="lic ' + K[2] + '">' + ic(K[1]) + '</div><div class="l"><b>' + esc(x.t) + '</b><span class="mut">' + esc(x.who) + (x.k === 'nhap' || x.k === 'kiem' ? (x.who ? ' · ' : '') + x.cnt + ' mặt hàng' : x.k === 'muon' || x.k === 'tra' ? ' · ' + x.cnt + ' sản phẩm' : x.k === 'ban' ? ' · ' + x.cnt + ' dòng' : '') + '</span></div>' +
          '<div class="r">' + (x.k === 'ban' || x.k === 'nhap' ? '<b>' + fmt(x.amt) + ' đ</b>' : x.k === 'kiem' ? '<b>' + (x.amt > 0 ? '+' : '') + fmt(x.amt) + '</b><div class="mut">chênh lệch</div>' : '') + '</div></div></div>';
      });
      $('ll').innerHTML = h || empty('doc', 'Chưa có hoạt động nào phù hợp.');
      Array.prototype.forEach.call($('ll').querySelectorAll('.lsi'), function (c) {
        c.onclick = function () {
          var x = l[+c.getAttribute('data-i')];
          if (x.k === 'ban') return go('hd', {loai: 'ban', id: x.id});
          if (x.k === 'muon' || x.k === 'tra') return go('hd', {loai: x.k, id: x.id});
          sheet('<h3>' + esc(x.t) + '</h3><p class="mut" style="margin:2px 0 8px">' + esc(x.d) + (x.who ? ' · ' + esc(x.who) : '') + '</p>' + (x.lines.length ? x.lines.map(function (t) { return '<div style="padding:8px 0;border-top:1px solid var(--line)">' + esc(t) + '</div>'; }).join('') : empty('doc', 'Không có chi tiết.')) + '<button class="btn sec block" id="ls_x" style="margin-top:14px">Đóng</button>');
          $('ls_x').onclick = closeSheet;
        };
      });
    }
    Array.prototype.forEach.call($('lf').querySelectorAll('button'), function (b) { b.onclick = function () { fl = b.getAttribute('data-f'); Array.prototype.forEach.call($('lf').querySelectorAll('button'), function (x) { x.classList.toggle('on', x === b); }); draw(); }; });
    $('q').oninput = draw; draw();
  });
};
/* ----- lưu trữ / cài đặt ----- */
function cfgCard() {
  var c = S.cfg || {}, b = String(c.tt || '').split(' - '), nh = b[0] || '', stk = b[1] || '', chu = b.slice(2).join(' - ');
  return '<div class="card"><h3>Thông tin nhà phân phối</h3><p class="mut" style="margin:4px 0 0">Tự động in lên hóa đơn, phiếu mượn, phiếu trả (cả các mẫu in trong file Google Sheets).</p>' +
    '<label>Tên nhà phân phối</label><input id="k_ten" value="' + esc(c.ten) + '" placeholder="Ví dụ: NPP Nguyễn Văn A"><div class="row"><div><label>Số điện thoại</label><input id="k_sdt" inputmode="tel" value="' + esc(c.sdt) + '"></div><div><label>Địa chỉ</label><input id="k_dc" value="' + esc(c.diachi) + '"></div></div>' +
    '<div class="row"><div><label>Ngân hàng</label><input id="k_nh" value="' + esc(nh) + '" placeholder="Ví dụ: Vietcombank"></div><div><label>Số tài khoản</label><input id="k_stk" inputmode="numeric" value="' + esc(stk) + '"></div></div><label>Chủ tài khoản</label><input id="k_chu" value="' + esc(chu) + '"><button class="btn block" id="k_ok" style="margin-top:14px">Lưu thông tin</button></div>';
}

V.luu = function () {
  var adm = S.role === 'admin';
  $('main').innerHTML = head('Lưu trữ & cài đặt') + '<div class="card"><div class="li"><div class="l"><h3>' + esc(S.name) + '</h3><span class="mut">' + (adm ? 'Quản trị viên' : 'Nhân viên') + '</span></div><button class="btn sec sm" id="chp">' + ic('cog') + 'Đổi mật khẩu</button></div></div>' +
    (adm ? cfgCard() + '<div class="grid"><div class="card" style="margin:0"><h3>Sao lưu</h3><p class="mut">Tạo một bản sao toàn bộ file vào Google Drive của chủ file.</p><button class="btn" id="bk">Sao lưu ngay</button><div id="bko" class="mut" style="margin-top:10px"></div></div>' +
    '<div class="card" style="margin:0"><h3>Dọn dòng mẫu</h3><p class="mut">Xóa các dòng có ghi chú "mẫu" trong Nhập hàng và Bán hàng.</p><button class="btn soft" id="sc">Kiểm tra</button><div id="sco" class="mut" style="margin-top:10px"></div></div>' +
    '<div class="card" style="margin:0"><h3>Lưu trữ phiếu mượn đã trả đủ</h3><p class="mut">Chuyển sang tab "Lưu trữ cho mượn" để danh sách gọn hơn. Không ảnh hưởng tồn kho. Phiếu bán không bị lưu trữ.</p><button class="btn soft" id="ar">Lưu trữ ngay</button></div>' +
    '<div class="card" style="margin:0"><h3>Tài khoản nhân viên</h3><div class="row"><div><label>Tên đăng nhập</label><input id="u_u" autocapitalize="none"></div><div><label>Họ tên</label><input id="u_n"></div><div><label>Vai trò</label><select id="u_r"><option value="staff">Nhân viên</option><option value="admin">Quản trị</option></select></div></div><button class="btn" id="u_add" style="margin-top:14px">Tạo tài khoản</button><div id="u_o" style="margin-top:10px"></div><div id="u_l" class="mut" style="margin-top:10px"></div></div></div>' : '') +
    '<button class="btn red block" id="out2" style="margin-top:16px">' + ic('out') + 'Đăng xuất</button>';
  $('chp').onclick = function () { $('app').classList.add('hidden'); $('chpw').classList.remove('hidden'); $('pcancel').classList.remove('hidden'); };
  $('out2').onclick = doOut;
  if (!adm) return;
  $('k_ok').onclick = function () {
    guard($('k_ok'), function () {
      return call('setCfg', {ten: $('k_ten').value, sdt: $('k_sdt').value, diachi: $('k_dc').value, nh: $('k_nh').value, stk: $('k_stk').value, chu: $('k_chu').value}).then(function (c) { S.cfg = c; applyBrand(); toast('Đã lưu. Các mẫu in đã cập nhật.'); });
    });
  };
  $('bk').onclick = function () { guard($('bk'), function () { return call('backup').then(function (r) { $('bko').innerHTML = 'Đã tạo: <a href="' + esc(r.url) + '" target="_blank">' + esc(r.ten) + '</a>'; toast('Đã sao lưu.'); }); }); };
  $('sc').onclick = function () {
    guard($('sc'), function () {
      return call('scanSample').then(function (r) {
        var t = r.nhap + r.ban;
        $('sco').innerHTML = t ? 'Tìm thấy ' + r.nhap + ' dòng nhập và ' + r.ban + ' dòng bán mẫu. <button class="btn red sm" id="del" style="margin-top:8px">Xóa ' + t + ' dòng</button>' : 'Không còn dòng mẫu.';
        if (t) $('del').onclick = function () { confirmBox('Xóa ' + t + ' dòng mẫu? Nên sao lưu trước.', 'Xóa').then(function (y) { if (y) guard($('del'), function () { return call('cleanSample').then(function (x) { $('sco').textContent = 'Đã xóa ' + x.nhap + ' dòng nhập, ' + x.ban + ' dòng bán.'; }); }); }); };
      });
    });
  };
  $('ar').onclick = function () { guard($('ar'), function () { return call('archiveLoans').then(function (r) { toast(r.so ? 'Đã lưu trữ ' + r.so + ' dòng.' : 'Chưa có phiếu mượn nào trả đủ.'); }); }); };
  $('u_add').onclick = function () {
    guard($('u_add'), function () {
      return call('addUser', {user: $('u_u').value, name: $('u_n').value, role: $('u_r').value}).then(function (r) { $('u_o').innerHTML = '<div class="tot" style="display:block">Tài khoản <b style="font-size:inherit">' + esc(r.user) + '</b>, mật khẩu tạm <b style="font-size:inherit">' + esc(r.pass) + '</b><div class="mut" style="margin-top:4px">Ghi lại ngay, sẽ không hiện lại. Người dùng phải đổi mật khẩu khi đăng nhập lần đầu.</div></div>'; listU(); });
    });
  };
  function listU() { call('listUsers').then(function (u) { $('u_l').textContent = 'Tài khoản hiện có: ' + u.map(function (x) { return x.user + ' (' + x.role + ')'; }).join(', '); }); }
  listU();
};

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
  lb[0].textContent = 'Tên đăng nhập (viết thường, không dấu)';
  lb[1].textContent = 'Mật khẩu (tối thiểu 8 ký tự)';
  $('lu').value = ''; $('lp').autocomplete = 'new-password'; $('lp').onkeydown = null;
  var d = document.createElement('div');
  d.innerHTML = '<label>Nhập lại mật khẩu</label><input id="lp2" type="password" autocomplete="new-password">';
  var dn = document.createElement('div');
  dn.innerHTML = '<label>Họ tên của bạn</label><input id="lfn" autocomplete="name" placeholder="Ví dụ: Nguyễn Văn A">';
  lb[0].parentNode.insertBefore(dn, lb[0]);
  $('lmsg').parentNode.insertBefore(d, $('lmsg'));
  var b = $('lbtn'); b.textContent = 'Tạo tài khoản và bắt đầu';
  b.onclick = function () {
    var m = $('lmsg'); m.textContent = '';
    if (!$('lfn').value.trim()) { m.textContent = 'Nhập họ tên của bạn.'; return; }
    if ($('lp').value.length < 8) { m.textContent = 'Mật khẩu tối thiểu 8 ký tự.'; return; }
    if ($('lp').value !== $('lp2').value) { m.textContent = 'Hai lần nhập chưa giống nhau.'; return; }
    b.disabled = true;
    run('firstSetup', [$('lu').value, $('lp').value, $('lfn').value]).then(function (r) {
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
function parseDate_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) throw new Error('Ngày không hợp lệ.');
  return new Date(+m[1], +m[2] - 1, +m[3]);
}
function lastRow_(sh, col) {
  var v = sh.getRange(2, col, sh.getMaxRows() - 1, 1).getValues(), last = 1;
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) !== '') last = i + 2;
  return last;
}
function nextNo_(sh, col, prefix) {
  var v = sh.getRange(2, col, sh.getMaxRows() - 1, 1).getValues(), mx = 0;
  var re = new RegExp('^' + prefix + '(\\d+)$');
  for (var i = 0; i < v.length; i++) { var m = re.exec(String(v[i][0])); if (m) mx = Math.max(mx, +m[1]); }
  return prefix + ('000' + (mx + 1)).slice(-3);
}
function ensureRows_(sh, upto) {
  var need = upto - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
}

/* ---------- tài khoản ---------- */
function users_(create) {
  var s = ss_().getSheetByName('Tài khoản');
  if (!s && create) {
    s = ss_().insertSheet('Tài khoản');
    s.getRange(1, 1, 1, 6).setValues([['Tên đăng nhập', 'Muối', 'Mã băm', 'Phải đổi mật khẩu', 'Họ tên', 'Vai trò']]);
    s.hideSheet();
  }
  return s;
}
function setUser_(user, pass, must, name, role) {
  var s = users_(true), v = s.getDataRange().getValues();
  var salt = Utilities.getUuid(), hash = sha_(salt + pass);
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === user.toLowerCase()) {
      s.getRange(i + 1, 2, 1, 3).setValues([[salt, hash, must]]);
      if (name) s.getRange(i + 1, 5).setValue(name);
      if (role) s.getRange(i + 1, 6).setValue(role);
      return 'cap-nhat';
    }
  }
  s.appendRow([user, salt, hash, must, name || user, role || 'staff']);
  return 'moi';
}
function khoiTaoAdmin() {
  var ui = SpreadsheetApp.getUi(), s = users_(true), v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === 'admin') {
      ui.alert('Tài khoản admin đã có. Quên mật khẩu thì dùng "Đặt lại mật khẩu một tài khoản".');
      return;
    }
  }
  var p = tempPass_();
  setUser_('admin', p, true, 'Quản trị', 'admin');
  ui.alert('Tài khoản: admin\nMật khẩu tạm: ' + p + '\n\nGhi lại ngay. Lần đăng nhập đầu tiên app sẽ bắt đổi mật khẩu.');
}
function datLaiMatKhau() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Đặt lại mật khẩu', 'Nhập tên đăng nhập cần đặt lại:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var u = r.getResponseText().trim().toLowerCase();
  var v = users_(true).getDataRange().getValues(), ok = false;
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).toLowerCase() === u) ok = true;
  if (!ok) { ui.alert('Không có tài khoản: ' + u); return; }
  var p = tempPass_();
  setUser_(u, p, true);
  ui.alert('Mật khẩu tạm của ' + u + ': ' + p + '\nĐăng nhập xong sẽ phải đổi mật khẩu.');
}

function login(user, pass) {
  user = String(user || '').trim().toLowerCase();
  pass = String(pass || '');
  var cache = CacheService.getScriptCache(), lk = 'fail_' + user, f = +cache.get(lk) || 0;
  if (f >= 5) return { ok: false, msg: 'Sai quá nhiều lần. Thử lại sau 10 phút.' };
  var s = users_(false);
  if (!s) return { ok: false, msg: 'Chưa khởi tạo tài khoản. Mở file Sheets, chạy menu Quản lý kho > Khởi tạo tài khoản quản trị.' };
  var v = s.getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === user && sha_(v[i][1] + pass) === v[i][2]) {
      cache.remove(lk);
      var token = Utilities.getUuid();
      var se = { u: user, name: v[i][4], role: v[i][5], must: v[i][3] === true || String(v[i][3]).toUpperCase() === 'TRUE' };
      cache.put('s_' + token, JSON.stringify(se), 21600);
      return { ok: true, token: token, name: se.name, role: se.role, must: se.must };
    }
  }
  cache.put(lk, String(f + 1), 600);
  return { ok: false, msg: 'Sai tên đăng nhập hoặc mật khẩu.' };
}
function session_(token) {
  var raw = CacheService.getScriptCache().get('s_' + token);
  if (!raw) throw new Error('HET_PHIEN');
  return JSON.parse(raw);
}
function logout(token) { CacheService.getScriptCache().remove('s_' + token); return true; }
function changePassword(token, oldp, newp) {
  var se = session_(token);
  newp = String(newp || '');
  if (newp.length < 8) throw new Error('Mật khẩu mới tối thiểu 8 ký tự.');
  if (newp === oldp) throw new Error('Mật khẩu mới phải khác mật khẩu cũ.');
  var v = users_(true).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][0]).toLowerCase() === se.u) {
      if (sha_(v[i][1] + oldp) !== v[i][2]) throw new Error('Mật khẩu cũ không đúng.');
      setUser_(se.u, newp, false);
      se.must = false;
      CacheService.getScriptCache().put('s_' + token, JSON.stringify(se), 21600);
      return true;
    }
  }
  throw new Error('Không tìm thấy tài khoản.');
}

/* ---------- thiết lập lần đầu (không cần menu) ---------- */
function setupStatus() {
  var s = users_(false);
  return !s || s.getLastRow() < 2;
}
function firstSetup(user, pass, ten) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!setupStatus()) return { ok: false, msg: 'Đã có tài khoản. Vui lòng đăng nhập.' };
    user = String(user || '').trim().toLowerCase();
    pass = String(pass || '');
    if (!/^[a-z0-9._-]{3,30}$/.test(user)) return { ok: false, msg: 'Tên đăng nhập 3-30 ký tự: chữ thường, số, . _ -' };
    if (pass.length < 8) return { ok: false, msg: 'Mật khẩu tối thiểu 8 ký tự.' };
    ten = String(ten || '').trim().slice(0, 60) || 'Quản trị';
    setUser_(user, pass, false, ten, 'admin');
    var token = Utilities.getUuid(), se = { u: user, name: ten, role: 'admin', must: false };
    CacheService.getScriptCache().put('s_' + token, JSON.stringify(se), 21600);
    return { ok: true, token: token, name: se.name, role: se.role, must: false };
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

/* ---------- dữ liệu nền ---------- */
function readProducts_() {
  var s = sheet_('Sản phẩm'), n = s.getMaxRows() - 1;
  var v = s.getRange(2, 1, n, 9).getValues(), out = [];
  v.forEach(function (r) {
    if (r[0] !== '') out.push({ ma: String(r[0]), ten: r[1], nhom: r[2], dvt: r[3], npp: +r[4] || 0, khtt: +r[5] || 0, le: +r[6] || 0, pv: +r[7] || 0, dau: +r[8] || 0 });
  });
  return out;
}
function prodMap_() { var m = {}; readProducts_().forEach(function (p) { m[p.ma] = p; }); return m; }
function readStock_() {
  var s = sheet_('Tồn kho'), v = s.getRange(2, 1, s.getMaxRows() - 1, 10).getValues(), out = [];
  v.forEach(function (r) {
    if (r[0] !== '') out.push({ ma: String(r[0]), ten: r[1], dau: +r[2] || 0, nhap: +r[3] || 0, ban: +r[4] || 0, ton: +r[5] || 0, giatri: +r[6] || 0, pv: +r[7] || 0, tt: r[8], muon: +r[9] || 0 });
  });
  return out;
}
function stockMap_() { var m = {}; readStock_().forEach(function (r) { m[r.ma] = r.ton; }); return m; }
function checkStock_(items) {
  var st = stockMap_(), need = {}, bad = [];
  items.forEach(function (i) { need[i.ma] = (need[i.ma] || 0) + i.sl; });
  Object.keys(need).forEach(function (m) {
    if (st[m] === undefined) bad.push(m + ': chưa có trong tab Tồn kho');
    else if (need[m] > st[m]) bad.push(m + ': cần ' + need[m] + ', trong kho còn ' + st[m]);
  });
  if (bad.length) throw new Error('Không đủ tồn kho:\n' + bad.join('\n'));
}
function normItems_(items, pm) {
  if (!items || !items.length) throw new Error('Chưa có mặt hàng nào.');
  return items.map(function (i, k) {
    var ma = String(i.ma || '').trim(), sl = Number(i.sl);
    if (!pm[ma]) throw new Error('Dòng ' + (k + 1) + ': mã "' + ma + '" không có trong tab Sản phẩm.');
    if (!(sl > 0)) throw new Error('Dòng ' + (k + 1) + ': số lượng phải lớn hơn 0.');
    var g = (i.gia === '' || i.gia === null || i.gia === undefined) ? '' : Number(i.gia);
    if (g !== '' && !(g >= 0)) throw new Error('Dòng ' + (k + 1) + ': giá không hợp lệ.');
    return { ma: ma, sl: sl, gia: g };
  });
}
function cfg_() {
  var s = ss_().getSheetByName('Cài đặt'), c = { ten: '', diachi: '', sdt: '', tt: '' };
  if (s) {
    var n = String(s.getRange('B3').getValue() || '').trim();
    if (n) c.ten = n;
    c.diachi = String(s.getRange('E3').getValue() || '');
    c.sdt = String(s.getRange('E4').getValue() || '');
    c.tt = String(s.getRange('E5').getValue() || '');
  }
  return c;
}

function setCfg_(p) {
  var s = ss_().getSheetByName('Cài đặt');
  if (!s) {
    s = ss_().insertSheet('Cài đặt');
    s.getRange('A3:A4').setValues([['Tên nhà phân phối'], ['Năm báo cáo']]);
    s.getRange('D3:D5').setValues([['Địa chỉ (in trên hóa đơn)'], ['Số điện thoại (in trên hóa đơn)'], ['Thanh toán (ngân hàng - STK - chủ TK)']]);
  }
  var ten = String(p.ten || '').trim().slice(0, 80);
  if (!ten) throw new Error('Nhập tên nhà phân phối.');
  var sdt = String(p.sdt || '').trim().slice(0, 30), dc = String(p.diachi || '').trim().slice(0, 200);
  var tt = [p.nh, p.stk, p.chu].map(function (x) { return String(x || '').trim().slice(0, 80); });
  while (tt.length && !tt[tt.length - 1]) tt.pop();
  s.getRange('B3').setValue(ten);
  s.getRange('E3').setValue(dc);
  s.getRange('E4').setNumberFormat('@').setValue(sdt);
  s.getRange('E5').setValue(tt.join(' - '));
  return cfg_();
}

/* ---------- nghiệp vụ ---------- */
function saveProduct_(p) {
  var ma = String(p.ma || '').trim();
  if (!ma || !String(p.ten || '').trim()) throw new Error('Cần mã và tên sản phẩm.');
  var s = sheet_('Sản phẩm'), col = s.getRange(2, 1, s.getMaxRows() - 1, 1).getValues(), row = 0, last = 1;
  for (var i = 0; i < col.length; i++) {
    if (String(col[i][0]) !== '') last = i + 2;
    if (String(col[i][0]) === ma) row = i + 2;
  }
  var old = row ? s.getRange(row, 9).getValue() : 0;
  var vals = [ma, p.ten, p.nhom || '', p.dvt || '', +p.npp || 0, +p.khtt || 0, +p.le || 0, +p.pv || 0, p.dau === undefined || p.dau === '' ? (+old || 0) : +p.dau];
  if (!row) row = last + 1;
  s.getRange(row, 1, 1, 9).setValues([vals]);
  return { ma: ma };
}

function sale_(p) {
  var pm = prodMap_(), items = normItems_(p.items, pm), ngay = parseDate_(p.ngay);
  var khach = String(p.khach || '').trim();
  if (!khach) throw new Error('Nhập tên khách hàng.');
  var loai = ['Lẻ', 'KHTT', 'NPP'].indexOf(p.loai) >= 0 ? p.loai : 'Lẻ';
  checkStock_(items);
  addCustIfNew_(khach);
  var sh = sheet_('Bán hàng'), no = nextNo_(sh, 2, 'PB'), r0 = lastRow_(sh, 2) + 1, n = items.length;
  ensureRows_(sh, r0 + n);
  sh.getRange(r0, 1, n, 5).setValues(items.map(function (i) { return [ngay, no, khach, loai, i.ma]; }));
  sh.getRange(r0, 7, n, 2).setValues(items.map(function (i) { return [i.sl, i.gia]; }));
  sh.getRange(r0, 14, n, 1).setValues(items.map(function (i, k) { return [k === 0 ? String(p.ghichu || '') : '']; }));
  return { id: no };
}
function loan_(p) {
  var pm = prodMap_(), items = normItems_(p.items, pm), ngay = parseDate_(p.ngay);
  var nguoi = String(p.nguoi || '').trim();
  if (!nguoi) throw new Error('Nhập tên người mượn.');
  checkStock_(items);
  var sh = sheet_('Hàng cho mượn'), no = nextNo_(sh, 2, 'PM'), r0 = lastRow_(sh, 2) + 1, n = items.length;
  ensureRows_(sh, r0 + n);
  sh.getRange(r0, 1, n, 4).setValues(items.map(function (i) { return [ngay, no, nguoi, i.ma]; }));
  sh.getRange(r0, 6, n, 1).setValues(items.map(function (i) { return [i.sl]; }));
  sh.getRange(r0, 11, n, 1).setValues(items.map(function (i, k) { return [k === 0 ? String(p.ghichu || '') : '']; }));
  return { id: no };
}
function purchase_(p) {
  var pm = prodMap_(), items = normItems_(p.items, pm), ngay = parseDate_(p.ngay);
  var sh = sheet_('Nhập hàng'), r0 = lastRow_(sh, 1) + 1, n = items.length;
  ensureRows_(sh, r0 + n);
  sh.getRange(r0, 1, n, 2).setValues(items.map(function (i) { return [ngay, i.ma]; }));
  sh.getRange(r0, 4, n, 2).setValues(items.map(function (i) { return [i.sl, i.gia]; }));
  sh.getRange(r0, 10, n, 1).setValues(items.map(function (i, k) { return [k === 0 ? String(p.ghichu || '') : '']; }));
  return { so: n };
}
function readLoans_() {
  var sh = sheet_('Hàng cho mượn'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 11).getValues(), pm = prodMap_(), out = [];
  v.forEach(function (r, i) {
    if (r[3] !== '' && r[1] !== '') out.push({ row: i + 2, ngay: r[0], phieu: String(r[1]), nguoi: r[2], ma: String(r[3]), ten: pm[r[3]] ? pm[r[3]].ten : r[4], dvt: pm[r[3]] ? pm[r[3]].dvt : '', muon: +r[5] || 0, tra: +r[7] || 0, ngaytra: r[6], ghichu: r[10] });
  });
  return out;
}
function openLoans_() {
  var g = {}, order = [];
  readLoans_().forEach(function (l) {
    if (l.muon - l.tra > 0) {
      if (!g[l.phieu]) { g[l.phieu] = { phieu: l.phieu, ngay: fmtDate_(l.ngay), nguoi: l.nguoi, items: [] }; order.push(l.phieu); }
      g[l.phieu].items.push({ ma: l.ma, ten: l.ten, muon: l.muon, tra: l.tra, con: l.muon - l.tra });
    }
  });
  return order.reverse().map(function (k) { return g[k]; });
}
function returnLoan_(p) {
  var ngay = parseDate_(p.ngay), sh = sheet_('Hàng cho mượn'), loans = readLoans_().filter(function (l) { return l.phieu === p.phieu; });
  if (!loans.length) throw new Error('Không thấy phiếu mượn ' + p.phieu);
  var any = false;
  (p.items || []).forEach(function (it) {
    var sl = Number(it.sl);
    if (!(sl > 0)) return;
    var left = sl;
    loans.filter(function (l) { return l.ma === it.ma; }).forEach(function (l) {
      if (left <= 0) return;
      var con = l.muon - l.tra;
      if (con <= 0) return;
      var t = Math.min(con, left);
      sh.getRange(l.row, 7).setValue(ngay);
      sh.getRange(l.row, 8).setValue(l.tra + t);
      l.tra += t; left -= t; any = true;
    });
    if (left > 0) throw new Error(it.ma + ': trả nhiều hơn số còn mượn.');
  });
  if (!any) throw new Error('Chưa nhập số lượng trả.');
  return { id: p.phieu };
}

function fmtDate_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'dd/MM/yyyy') : String(d || ''); }

function listDocs_(p) {
  var out = [], seen = {};
  if (p.loai === 'ban') {
    var sh = sheet_('Bán hàng'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 13).getValues();
    v.forEach(function (r) {
      if (r[1] === '') return;
      var k = String(r[1]);
      if (!seen[k]) { seen[k] = { id: k, ngay: fmtDate_(r[0]), ten: r[2], tong: 0 }; out.push(seen[k]); }
      seen[k].tong += +r[9] || 0;
    });
  } else {
    readLoans_().forEach(function (l) {
      if (!seen[l.phieu]) { seen[l.phieu] = { id: l.phieu, ngay: fmtDate_(l.ngay), ten: l.nguoi, tong: 0, con: 0 }; out.push(seen[l.phieu]); }
      seen[l.phieu].tong += l.muon; seen[l.phieu].con += l.muon - l.tra;
    });
  }
  return out.reverse().slice(0, 80);
}
function getDoc_(p) {
  var pm = prodMap_(), c = cfg_(), d = { loai: p.loai, id: p.id, cfg: c, items: [], tong: 0 };
  if (p.loai === 'ban') {
    var sh = sheet_('Bán hàng'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 14).getValues();
    v.forEach(function (r) {
      if (String(r[1]) !== p.id) return;
      d.ngay = fmtDate_(r[0]); d.ten = r[2]; d.ghichu = d.ghichu || r[13];
      if (!d.kh) { d.kh = readCust_().filter(function (c) { return c.ten.toLowerCase() === String(r[2]).trim().toLowerCase(); })[0] || {}; }
      var it = { ten: r[5], dvt: pm[r[4]] ? pm[r[4]].dvt : '', sl: +r[6] || 0, gia: +r[8] || 0, tt: +r[9] || 0 };
      d.items.push(it); d.tong += it.tt;
    });
  } else {
    var ls = readLoans_().filter(function (l) { return l.phieu === p.id; }), mx = '';
    ls.forEach(function (l) {
      d.ngay = fmtDate_(l.ngay); d.ten = l.nguoi; d.ghichu = d.ghichu || l.ghichu;
      if (l.ngaytra instanceof Date && (!mx || l.ngaytra > mx)) mx = l.ngaytra;
      d.items.push({ ten: l.ten, dvt: l.dvt, sl: l.muon, tra: l.tra, con: l.muon - l.tra });
    });
    d.ngaytra = mx ? fmtDate_(mx) : '';
  }
  if (!d.items.length) throw new Error('Không thấy phiếu ' + p.id);
  return d;
}

/* ---------- lưu trữ / dọn dữ liệu ---------- */
function isSample_(t) { return /m[ẫâ]u/i.test(String(t || '')); }
function scanSample_() {
  var a = sheet_('Nhập hàng').getRange(2, 10, sheet_('Nhập hàng').getMaxRows() - 1, 1).getValues(), b = sheet_('Bán hàng').getRange(2, 14, sheet_('Bán hàng').getMaxRows() - 1, 1).getValues();
  return { nhap: a.filter(function (r) { return isSample_(r[0]); }).length, ban: b.filter(function (r) { return isSample_(r[0]); }).length };
}
function cleanSample_() {
  var done = { nhap: 0, ban: 0 };
  [['Nhập hàng', 10, 'nhap'], ['Bán hàng', 14, 'ban']].forEach(function (c) {
    var sh = sheet_(c[0]), v = sh.getRange(2, c[1], sh.getMaxRows() - 1, 1).getValues();
    for (var i = v.length - 1; i >= 0; i--) if (isSample_(v[i][0])) { sh.deleteRow(i + 2); done[c[2]]++; }
  });
  return done;
}
function archiveLoans_() {
  var sh = sheet_('Hàng cho mượn'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 11).getValues(), rows = [], del = [];
  v.forEach(function (r, i) { if (r[3] !== '' && (+r[5] || 0) > 0 && (+r[5]) - (+r[7] || 0) <= 0) { rows.push([r[0], r[1], r[2], r[3], r[5], r[6], r[7], r[10]]); del.push(i + 2); } });
  if (!del.length) return { so: 0 };
  var ar = ss_().getSheetByName('Lưu trữ cho mượn');
  if (!ar) { ar = ss_().insertSheet('Lưu trữ cho mượn'); ar.getRange(1, 1, 1, 8).setValues([['Ngày mượn', 'Số phiếu', 'Người mượn', 'Mã SP', 'SL mượn', 'Ngày trả', 'SL đã trả', 'Ghi chú']]); }
  ar.getRange(ar.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
  for (var i = del.length - 1; i >= 0; i--) sh.deleteRow(del[i]);
  return { so: del.length };
}
function backup_() {
  var name = ss_().getName() + ' - BẢN LƯU ' + Utilities.formatDate(new Date(), TZ, 'dd-MM-yyyy HH-mm');
  var f = DriveApp.getFileById(ss_().getId()).makeCopy(name);
  return { ten: name, url: f.getUrl() };
}
function addUser_(p) {
  var u = String(p.user || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(u)) throw new Error('Tên đăng nhập 3-30 ký tự: chữ thường, số, . _ -');
  var v = users_(true).getDataRange().getValues();
  for (var i = 1; i < v.length; i++) if (String(v[i][0]).toLowerCase() === u && !p.reset) throw new Error('Tên đăng nhập đã có.');
  var t = tempPass_();
  setUser_(u, t, true, p.name || u, p.role === 'admin' ? 'admin' : 'staff');
  return { user: u, pass: t };
}
function listUsers_() {
  var v = users_(true).getDataRange().getValues();
  return v.slice(1).map(function (r) { return { user: r[0], name: r[4], role: r[5] }; });
}

/* ---------- khách hàng ---------- */
function custSheet_() {
  var s = ss_().getSheetByName('Khách hàng');
  if (!s) {
    s = ss_().insertSheet('Khách hàng');
    s.getRange(1, 1, 1, 4).setValues([['Tên khách hàng', 'Điện thoại', 'Địa chỉ', 'Ghi chú']]);
    s.getRange(2, 2, s.getMaxRows() - 1, 1).setNumberFormat('@');
    s.setFrozenRows(1);
  }
  return s;
}
function readCust_() {
  var s = custSheet_(), v = s.getRange(2, 1, s.getMaxRows() - 1, 4).getValues(), tot = {}, cnt = {};
  var b = sheet_('Bán hàng'), bv = b.getRange(2, 2, b.getMaxRows() - 1, 9).getValues(), seen = {};
  bv.forEach(function (r) {
    if (r[0] === '') return;
    var k = String(r[1]).trim().toLowerCase();
    tot[k] = (tot[k] || 0) + (+r[8] || 0);
    if (!seen[r[0]]) { seen[r[0]] = 1; cnt[k] = (cnt[k] || 0) + 1; }
  });
  var out = [];
  v.forEach(function (r) {
    if (String(r[0]).trim() === '') return;
    var k = String(r[0]).trim().toLowerCase();
    out.push({ ten: String(r[0]).trim(), sdt: String(r[1] || ''), diachi: String(r[2] || ''), ghichu: String(r[3] || ''), tong: tot[k] || 0, phieu: cnt[k] || 0 });
  });
  return out;
}
function saveCust_(p) {
  var ten = String(p.ten || '').trim();
  if (!ten) throw new Error('Nhập tên khách hàng.');
  var s = custSheet_(), col = s.getRange(2, 1, s.getMaxRows() - 1, 1).getValues(), row = 0, last = 1, key = String(p.goc || ten).trim().toLowerCase();
  for (var i = 0; i < col.length; i++) {
    var c = String(col[i][0]).trim().toLowerCase();
    if (c !== '') last = i + 2;
    if (c === key) row = i + 2;
  }
  if (!row) {
    for (var j = 0; j < col.length; j++) if (String(col[j][0]).trim().toLowerCase() === ten.toLowerCase()) throw new Error('Khách hàng này đã có.');
    row = last + 1;
  }
  s.getRange(row, 2).setNumberFormat('@');
  s.getRange(row, 1, 1, 4).setValues([[ten, String(p.sdt || ''), String(p.diachi || ''), String(p.ghichu || '')]]);
  return { ten: ten };
}
function addCustIfNew_(ten) {
  var s = custSheet_(), col = s.getRange(2, 1, s.getMaxRows() - 1, 1).getValues(), last = 1;
  for (var i = 0; i < col.length; i++) {
    var c = String(col[i][0]).trim();
    if (c !== '') last = i + 2;
    if (c.toLowerCase() === ten.toLowerCase()) return;
  }
  s.getRange(last + 1, 1).setValue(ten);
}
function custHistory_(p) {
  var b = sheet_('Bán hàng'), v = b.getRange(2, 1, b.getMaxRows() - 1, 10).getValues(), g = {}, out = [];
  v.forEach(function (r) {
    if (String(r[2]).trim().toLowerCase() !== String(p.ten).trim().toLowerCase() || r[1] === '') return;
    if (!g[r[1]]) { g[r[1]] = { id: String(r[1]), ngay: fmtDate_(r[0]), tong: 0 }; out.push(g[r[1]]); }
    g[r[1]].tong += +r[9] || 0;
  });
  return out.reverse();
}


/* ---------- kiểm kho ---------- */
function stockCount_(p, se) {
  var items = p.items || [];
  if (!items.length) throw new Error('Chưa có số thực tế nào.');
  var st = {};
  readStock_().forEach(function (r) { st[r.ma] = r; });
  var sp = sheet_('Sản phẩm'), col = sp.getRange(2, 1, sp.getMaxRows() - 1, 1).getValues(), pos = {};
  for (var i = 0; i < col.length; i++) if (String(col[i][0]) !== '') pos[String(col[i][0])] = i + 2;
  var logs = [], now = new Date();
  items.forEach(function (it, k) {
    var ma = String(it.ma || ''), tt = Number(it.tt);
    if (!st[ma] || !pos[ma]) throw new Error('Dòng ' + (k + 1) + ': mã "' + ma + '" không có trong kho.');
    if (!(tt >= 0)) throw new Error(ma + ': số thực tế không hợp lệ.');
    var df = tt - st[ma].ton;
    if (df === 0) return;
    var cell = sp.getRange(pos[ma], 9);
    cell.setValue((+cell.getValue() || 0) + df);
    logs.push([now, se.u, ma, st[ma].ten, st[ma].ton, tt, df, String(p.ghichu || '')]);
  });
  if (logs.length) {
    var lg = ss_().getSheetByName('Lịch sử kiểm kho');
    if (!lg) {
      lg = ss_().insertSheet('Lịch sử kiểm kho');
      lg.getRange(1, 1, 1, 8).setValues([['Thời gian', 'Người kiểm', 'Mã SP', 'Tên sản phẩm', 'Tồn hệ thống', 'Thực tế', 'Chênh lệch', 'Ghi chú']]);
      lg.setFrozenRows(1);
    }
    lg.getRange(lg.getLastRow() + 1, 1, logs.length, 8).setValues(logs);
    lg.getRange(2, 1, lg.getMaxRows() - 1, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  }
  return { so: logs.length };
}

/* ---------- tổng quan ---------- */
function dash_() {
  var st = readStock_(), tz = TZ, now = new Date();
  var hn = Utilities.formatDate(now, tz, 'yyyyMMdd'), th = Utilities.formatDate(now, tz, 'yyyyMM');
  var sh = sheet_('Bán hàng'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 13).getValues();
  var pmk = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth() - 1, 15), tz, 'yyyyMM'), prev = 0, topq = {};
  var out = { homnay: { dt: 0, phieu: 0 }, thang: { dt: 0, phieu: 0, pv: 0, lai: 0, truoc: 0, top: [] }, ton: { giatri: 0, sl: 0 }, muon: { phieu: 0, sl: 0 }, tuan: [], canh: [] };
  var day = {}, seenH = {}, seenT = {};
  v.forEach(function (r) {
    if (r[1] === '' || !(r[0] instanceof Date)) return;
    var k = Utilities.formatDate(r[0], tz, 'yyyyMMdd'), m = k.slice(0, 6), t = +r[9] || 0;
    day[k] = (day[k] || 0) + t;
    if (m === pmk) prev += t;
    if (m === th) { out.thang.pv += +r[12] || 0; out.thang.lai += +r[11] || 0; topq[r[4]] = (topq[r[4]] || 0) + (+r[6] || 0); }
    if (m === th) { out.thang.dt += t; if (!seenT[r[1]]) { seenT[r[1]] = 1; out.thang.phieu++; } }
    if (k === hn) { out.homnay.dt += t; if (!seenH[r[1]]) { seenH[r[1]] = 1; out.homnay.phieu++; } }
  });
  out.thang.truoc = prev;
  out.thang.top = Object.keys(topq).map(function (k) { return { ma: k, sl: topq[k] }; }).sort(function (a, b) { return b.sl - a.sl; }).slice(0, 5);
  var pmap = prodMap_(); out.thang.top.forEach(function (x) { x.ten = pmap[x.ma] ? pmap[x.ma].ten : x.ma; });
  for (var i = 6; i >= 0; i--) {
    var d = new Date(now.getTime() - i * 86400000);
    out.tuan.push({ d: Utilities.formatDate(d, tz, 'dd/MM'), v: day[Utilities.formatDate(d, tz, 'yyyyMMdd')] || 0 });
  }
  st.forEach(function (r) {
    out.ton.giatri += r.giatri; if (r.ton > 0) out.ton.sl += r.ton;
    if (r.ton <= 0 || /Sắp|Hết|Âm/i.test(String(r.tt))) out.canh.push({ ma: r.ma, ten: r.ten, ton: r.ton });
  });
  out.canh.sort(function (a, b) { return a.ton - b.ton; });
  out.canh = out.canh.slice(0, 8);
  try { out.gc = wlNews_(); } catch (e) { out.gc = null; }
  openLoans_().forEach(function (l) { out.muon.phieu++; l.items.forEach(function (i) { out.muon.sl += i.con; }); });
  return out;
}

/* ---------- chăm sóc giảm cân ---------- */
var WL_H_ = ['Mã', 'Họ tên', 'Điện thoại', 'Tuổi', 'Giới tính', 'Cao (cm)', 'Cân ban đầu (kg)', 'Cân mục tiêu (kg)', 'Ngày bắt đầu', 'Ghi chú'];
var WLG_H_ = ['Ngày', 'Mã', 'Cân (kg)', 'Ghi chú', 'Người nhập'];
var WLC_H_ = ['Mã khách', 'Ngày bắt đầu', 'Số ngày dùng', 'Liệu trình', 'Ghi chú'];
var NHAC_ = 7;
function wlSheet_(name, head) {
  var s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d1fae5');
    s.setFrozenRows(1);
  }
  return s;
}
function dnum_(d) {
  var s = Utilities.formatDate(d, TZ, 'yyyy-MM-dd').split('-');
  return Math.round(Date.UTC(+s[0], +s[1] - 1, +s[2]) / 86400000);
}
function dstr_(n) {
  var d = new Date(n * 86400000), p = function (x) { return ('0' + x).slice(-2); };
  return p(d.getUTCDate()) + '/' + p(d.getUTCMonth() + 1) + '/' + d.getUTCFullYear();
}
function todayN_() { return dnum_(new Date()); }
function wlRows_(name, head, ncol) {
  var s = wlSheet_(name, head), n = s.getLastRow();
  return n > 1 ? s.getRange(2, 1, n - 1, ncol).getValues() : [];
}
function wlClients_() {
  var out = [];
  wlRows_('Giảm cân', WL_H_, 10).forEach(function (r) {
    if (r[0] === '') return;
    out.push({ ma: String(r[0]), ten: String(r[1]), sdt: String(r[2] || ''), tuoi: +r[3] || 0, gt: String(r[4] || ''), cao: +r[5] || 0, can0: +r[6] || 0, muc: +r[7] || 0, bd: r[8] instanceof Date ? dnum_(r[8]) : todayN_(), ghichu: String(r[9] || '') });
  });
  return out;
}
function wlLogs_() {
  var out = [];
  wlRows_('Theo dõi cân', WLG_H_, 5).forEach(function (r) {
    if (r[0] === '' || !(r[0] instanceof Date)) return;
    out.push({ t: dnum_(r[0]), ma: String(r[1]), w: +r[2] || 0, gc: String(r[3] || ''), ai: String(r[4] || '') });
  });
  return out;
}
function wlCourses_() {
  var out = [];
  wlRows_('Liệu trình', WLC_H_, 5).forEach(function (r) {
    if (r[0] === '' || !(r[1] instanceof Date)) return;
    out.push({ ma: String(r[0]), bd: dnum_(r[1]), days: +r[2] || 0, ten: String(r[3] || ''), gc: String(r[4] || '') });
  });
  return out;
}
function wlCourseOf_(ma, courses) {
  var l = courses.filter(function (x) { return x.ma === ma && x.days > 0; }).sort(function (a, b) { return a.bd - b.bd; });
  if (!l.length) return null;
  var c = l[l.length - 1], tn = todayN_(), end = c.bd + c.days, left = end - tn;
  return { ten: c.ten || 'Liệu trình', bd: dstr_(c.bd), days: c.days, end: dstr_(end), left: left, st: left < 0 ? 'het' : left <= NHAC_ ? 'sap' : 'con', lan: l.length };
}
/* Phân tích một khách: hồi quy tuyến tính (bình phương tối thiểu) trên các lần cân gần nhất,
   rồi ngoại suy tới ngày chạm cân mục tiêu. */
function wlCalc_(c, logs, full, courses) {
  var by = {};
  logs.forEach(function (l) { if (l.ma === c.ma && l.w > 0) by[l.t] = l; });
  if (!by[c.bd]) by[c.bd] = { t: c.bd, w: c.can0, gc: 'Cân ban đầu', ai: '' };
  var pts = Object.keys(by).map(function (k) { return by[k]; }).sort(function (a, b) { return a.t - b.t; });
  var last = pts[pts.length - 1], cur = last.w, tn = todayN_();
  var dir = c.muc < c.can0 ? -1 : 1;
  var reached = dir < 0 ? cur <= c.muc : cur >= c.muc;
  var tot = Math.abs(c.can0 - c.muc);
  var prog = tot > 0 ? Math.max(0, Math.min(100, (dir < 0 ? c.can0 - cur : cur - c.can0) / tot * 100)) : 100;
  var r = { ma: c.ma, ten: c.ten, sdt: c.sdt, cur: Math.round(cur * 10) / 10, muc: c.muc, can0: c.can0, mat: Math.round((c.can0 - cur) * 10) / 10, conlai: Math.round(Math.abs(cur - c.muc) * 10) / 10, prog: Math.round(prog), reached: reached, dir: dir, nlog: pts.length, lastN: last.t, lastD: dstr_(last.t), ago: tn - last.t, bmi: c.cao > 0 ? Math.round(cur / Math.pow(c.cao / 100, 2) * 10) / 10 : 0, du: false, why: '' };
  var use = pts.slice(-14), span = use[use.length - 1].t - use[0].t;
  if (reached) { r.why = 'Đã đạt cân mục tiêu.'; }
  else if (use.length < 2 || span < 3) { r.why = 'Cần thêm số cân (ít nhất 2 lần cân cách nhau từ 3 ngày) để dự đoán.'; }
  else {
    var t0 = use[0].t, n = use.length, sx = 0, sy = 0, sxx = 0, sxy = 0;
    use.forEach(function (p) { var x = p.t - t0; sx += x; sy += p.w; sxx += x * x; sxy += x * p.w; });
    var den = n * sxx - sx * sx, slope = den ? (n * sxy - sx * sy) / den : 0, icp = (sy - slope * sx) / n;
    var fit = icp + slope * (last.t - t0);
    r.tuan = Math.round(slope * 7 * 100) / 100;
    if (slope * dir <= 0.0001) { r.why = 'Xu hướng cân nặng hiện chưa đi về phía mục tiêu.'; }
    else {
      var days = Math.ceil(Math.max(0, (c.muc - fit) / slope));
      if (days > 730) r.why = 'Tốc độ hiện tại quá chậm (trên 2 năm mới tới đích).';
      else { r.du = true; r.days = days; r.etaN = last.t + days; r.eta = dstr_(last.t + days); r.conNgay = last.t + days - tn; r.fit = Math.round(fit * 10) / 10; r.slope = slope; r.t0 = t0; r.icp = icp; }
      if (dir < 0 && -slope * 7 > cur * 0.01) r.nhanh = true;
    }
  }
  r.lt = wlCourseOf_(c.ma, courses || []);
  if (full) {
    r.pts = pts.map(function (p) { return { n: p.t, d: dstr_(p.t).slice(0, 5), w: p.w, gc: p.gc }; });
    if (r.du) r.proj = [{ n: last.t, w: r.fit }, { n: r.etaN, w: c.muc }];
  }
  return r;
}
function wlList_() {
  var logs = wlLogs_(), cs = wlCourses_();
  return wlClients_().map(function (c) { return wlCalc_(c, logs, false, cs); });
}
function wlGet_(p) {
  var logs = wlLogs_(), cs = wlCourses_(), c = wlClients_().filter(function (x) { return x.ma === p.ma; })[0];
  if (!c) throw new Error('Không thấy hồ sơ này.');
  var r = wlCalc_(c, logs, true, cs);
  r.lts = cs.filter(function (x) { return x.ma === c.ma; }).sort(function (a, b) { return b.bd - a.bd; }).slice(0, 6).map(function (x) { return { d: dstr_(x.bd), days: x.days, ten: x.ten }; });
  r.info = c;
  r.bd = dstr_(c.bd);
  r.hist = logs.filter(function (l) { return l.ma === c.ma; }).sort(function (a, b) { return b.t - a.t; }).slice(0, 15).map(function (l) { return { n: l.t, d: dstr_(l.t), w: l.w, gc: l.gc }; });
  return r;
}
function wlSave_(p) {
  var ten = String(p.ten || '').trim();
  if (!ten) throw new Error('Nhập họ tên khách.');
  var tuoi = +p.tuoi, cao = +p.cao, can0 = +p.can0, muc = +p.muc;
  if (!(tuoi >= 1 && tuoi <= 120)) throw new Error('Tuổi không hợp lệ.');
  if (!(cao >= 50 && cao <= 250)) throw new Error('Chiều cao (cm) không hợp lệ.');
  if (!(can0 >= 20 && can0 <= 300)) throw new Error('Cân nặng ban đầu (kg) không hợp lệ.');
  if (!(muc >= 20 && muc <= 300)) throw new Error('Cân cần đạt (kg) không hợp lệ.');
  var s = wlSheet_('Giảm cân', WL_H_), v = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues() : [], row = 0, ma = String(p.ma || '');
  for (var i = 0; i < v.length; i++) if (ma && String(v[i][0]) === ma) row = i + 2;
  if (!row) { ma = nextNo_(s, 1, 'GC'); row = s.getLastRow() + 1; }
  var bd = p.bd ? parseDate_(p.bd) : new Date();
  s.getRange(row, 1, 1, 10).setValues([[ma, ten, String(p.sdt || ''), tuoi, String(p.gt || ''), cao, can0, muc, bd, String(p.ghichu || '')]]);
  if (p.addCust) addCustIfNew_(ten);
  return { ma: ma };
}
function wlLog_(p, se) {
  var w = Number(p.can);
  if (!(w >= 20 && w <= 300)) throw new Error('Số cân (kg) không hợp lệ.');
  var ngay = parseDate_(p.ngay), n = dnum_(ngay);
  if (n > todayN_() + 1) throw new Error('Không nhập số cân của ngày chưa tới.');
  if (!wlClients_().some(function (c) { return c.ma === p.ma; })) throw new Error('Không thấy hồ sơ này.');
  var s = wlSheet_('Theo dõi cân', WLG_H_), last = s.getLastRow(), v = last > 1 ? s.getRange(2, 1, last - 1, 2).getValues() : [], row = 0;
  for (var i = 0; i < v.length; i++) if (String(v[i][1]) === String(p.ma) && v[i][0] instanceof Date && dnum_(v[i][0]) === n) row = i + 2;
  if (!row) row = last + 1;
  s.getRange(row, 1, 1, 5).setValues([[ngay, p.ma, w, String(p.ghichu || ''), se.name]]);
  return { ma: p.ma };
}
function wlCourse_(p) {
  var days = Math.round(Number(p.days)), ten = String(p.ten || '').trim().slice(0, 80) || 'Liệu trình giảm cân';
  if (!(days >= 1 && days <= 365)) throw new Error('Số ngày dùng phải từ 1 đến 365.');
  if (!wlClients_().some(function (c) { return c.ma === p.ma; })) throw new Error('Không thấy hồ sơ này.');
  var bd = p.bd ? parseDate_(p.bd) : new Date();
  var s = wlSheet_('Liệu trình', WLC_H_);
  s.getRange(s.getLastRow() + 1, 1, 1, 5).setValues([[p.ma, bd, days, ten, String(p.ghichu || '')]]);
  return { ma: p.ma };
}
function wlDelLog_(p) {
  var s = wlSheet_('Theo dõi cân', WLG_H_), last = s.getLastRow();
  if (last < 2) return { ok: false };
  var v = s.getRange(2, 1, last - 1, 2).getValues(), n = Number(p.n);
  for (var i = v.length - 1; i >= 0; i--) if (String(v[i][1]) === String(p.ma) && v[i][0] instanceof Date && dnum_(v[i][0]) === n) { s.deleteRow(i + 2); return { ok: true }; }
  return { ok: false };
}
function wlDel_(p) {
  var s = wlSheet_('Giảm cân', WL_H_), g = wlSheet_('Theo dõi cân', WLG_H_), i;
  var gv = g.getLastRow() > 1 ? g.getRange(2, 1, g.getLastRow() - 1, 2).getValues() : [];
  for (i = gv.length - 1; i >= 0; i--) if (String(gv[i][1]) === String(p.ma)) g.deleteRow(i + 2);
  var cc = wlSheet_('Liệu trình', WLC_H_), cv = cc.getLastRow() > 1 ? cc.getRange(2, 1, cc.getLastRow() - 1, 1).getValues() : [];
  for (i = cv.length - 1; i >= 0; i--) if (String(cv[i][0]) === String(p.ma)) cc.deleteRow(i + 2);
  var sv = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues() : [];
  for (i = sv.length - 1; i >= 0; i--) if (String(sv[i][0]) === String(p.ma)) s.deleteRow(i + 2);
  return { ok: true };
}
var TIPS_ = [
  'Uống đủ nước trong ngày, có thể uống một ly nước trước bữa ăn để đỡ ăn quá nhiều.',
  'Ngủ đủ 7-8 tiếng giúp kiểm soát cảm giác thèm ăn tốt hơn.',
  'Cân vào cùng một giờ mỗi sáng, sau khi đi vệ sinh, để số cân so sánh được với nhau.',
  'Giảm khoảng 0,5-1 kg mỗi tuần là tốc độ an toàn, giảm quá nhanh dễ mệt và dễ tăng lại.',
  'Đi bộ nhanh 30 phút mỗi ngày là cách vận động đơn giản và bền nhất.',
  'Ăn chậm, nhai kỹ, dừng khi thấy no khoảng 80%.',
  'Số cân dao động 0,5-1 kg giữa các ngày là bình thường, hãy nhìn xu hướng cả tuần.'
];
function wlNews_() {
  var l = wlList_();
  var o = { tai: [], tong: l.length, dat: 0, dang: 0, mat: 0, tb: 0, chua: [], sap: [], top: [], nhanh: [], tip: TIPS_[todayN_() % TIPS_.length] };
  l.forEach(function (r) {
    if (r.reached) o.dat++; else o.dang++;
    if (r.mat > 0) o.mat += r.mat;
    if (!r.reached && r.ago >= 3) o.chua.push({ ten: r.ten, ago: r.ago });
    if (r.du && r.conNgay <= 14) o.sap.push({ ten: r.ten, eta: r.eta, con: Math.max(0, r.conNgay) });
    if (r.nhanh) o.nhanh.push(r.ten);
    if (r.lt && r.lt.st !== 'con' && r.lt.left >= -90) o.tai.push({ ma: r.ma, ten: r.ten, sdt: r.sdt, lt: r.lt.ten, end: r.lt.end, left: r.lt.left });
  });
  o.mat = Math.round(o.mat * 10) / 10;
  o.tb = l.length ? Math.round(o.mat / l.length * 10) / 10 : 0;
  o.top = l.filter(function (r) { return r.mat > 0; }).sort(function (a, b) { return b.mat - a.mat; }).slice(0, 3).map(function (r) { return { ten: r.ten, mat: r.mat }; });
  o.tai.sort(function (a, b) { return a.left - b.left; }); o.taiN = o.tai.length; o.tai = o.tai.slice(0, 8);
  o.chua.sort(function (a, b) { return b.ago - a.ago; }); o.chua = o.chua.slice(0, 6);
  o.sap.sort(function (a, b) { return a.con - b.con; }); o.sap = o.sap.slice(0, 5);
  return o;
}

/* ---------- lịch sử hoạt động ---------- */
function pdate_(v) {
  if (v instanceof Date) return dnum_(v);
  var m = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(v || ''));
  return m ? Math.round(Date.UTC(+m[3], +m[2] - 1, +m[1]) / 86400000) : 0;
}
function history_() {
  var out = [], pm = {}, seq = 0;
  try { pm = prodMap_(); } catch (e) {}
  function add(o) { o.o = seq++; out.push(o); }
  function nm(ma) { return pm[ma] ? pm[ma].ten : ma; }
  try {
    var sh = sheet_('Bán hàng'), v = sh.getRange(2, 1, sh.getMaxRows() - 1, 13).getValues(), seen = {};
    v.forEach(function (r) {
      if (r[1] === '' || !(r[0] instanceof Date)) return;
      var k = String(r[1]), e = seen[k];
      if (!e) { e = seen[k] = { k: 'ban', n: dnum_(r[0]), d: fmtDate_(r[0]), t: 'Bán hàng ' + k, who: String(r[2] || ''), amt: 0, cnt: 0, id: k, lines: [] }; add(e); }
      e.amt += +r[9] || 0; e.cnt++; e.lines.push(nm(r[4]) + ' x ' + (+r[6] || 0));
    });
  } catch (e) {}
  try {
    var nh = sheet_('Nhập hàng'), nv = nh.getRange(2, 1, nh.getMaxRows() - 1, 10).getValues(), g = {};
    nv.forEach(function (r) {
      if (r[1] === '' || !(r[0] instanceof Date)) return;
      var k = fmtDate_(r[0]), e = g[k];
      if (!e) { e = g[k] = { k: 'nhap', n: dnum_(r[0]), d: k, t: 'Nhập hàng', who: '', amt: 0, cnt: 0, lines: [] }; add(e); }
      e.amt += +r[6] || 0; e.cnt++; e.lines.push(nm(r[1]) + ' x ' + (+r[3] || 0));
    });
  } catch (e) {}
  try {
    var mp = {}, tp = {};
    readLoans_().forEach(function (l) {
      var m = mp[l.phieu];
      if (!m) { m = mp[l.phieu] = { k: 'muon', n: pdate_(l.ngay), d: fmtDate_(l.ngay), t: 'Cho mượn ' + l.phieu, who: String(l.nguoi || ''), amt: 0, cnt: 0, id: l.phieu, lines: [] }; add(m); }
      m.cnt += l.muon; m.lines.push(l.ten + ' x ' + l.muon);
      if (l.tra > 0 && l.ngaytra instanceof Date) {
        var t = tp[l.phieu];
        if (!t) { t = tp[l.phieu] = { k: 'tra', n: dnum_(l.ngaytra), d: fmtDate_(l.ngaytra), t: 'Trả hàng ' + l.phieu, who: String(l.nguoi || ''), amt: 0, cnt: 0, id: l.phieu, lines: [] }; add(t); }
        if (dnum_(l.ngaytra) > t.n) { t.n = dnum_(l.ngaytra); t.d = fmtDate_(l.ngaytra); }
        t.cnt += l.tra; t.lines.push(l.ten + ' x ' + l.tra);
      }
    });
  } catch (e) {}
  try {
    var kv = wlRows_('Lịch sử kiểm kho', ['Thời gian', 'Người kiểm', 'Mã SP', 'Tên sản phẩm', 'Tồn hệ thống', 'Thực tế', 'Chênh lệch', 'Ghi chú'], 8), kg = {};
    kv.forEach(function (r) {
      if (r[2] === '') return;
      var key = String(r[0]) + '|' + r[1], e = kg[key];
      if (!e) { e = kg[key] = { k: 'kiem', n: pdate_(r[0]), d: String(r[0] instanceof Date ? fmtDate_(r[0]) : String(r[0]).slice(0, 10)), t: 'Kiểm kho', who: String(r[1] || '') + (r[0] instanceof Date ? '' : ' · ' + String(r[0]).slice(11, 16)), amt: 0, cnt: 0, lines: [] }; add(e); }
      e.cnt++; e.amt += +r[6] || 0; e.lines.push(String(r[3] || r[2]) + ': hệ thống ' + r[4] + ', thực tế ' + r[5] + ' (lệch ' + (+r[6] > 0 ? '+' : '') + (+r[6] || 0) + ')');
    });
  } catch (e) {}
  try {
    var cn = {}; wlClients_().forEach(function (c) { cn[c.ma] = c.ten; });
    wlLogs_().forEach(function (l) { add({ k: 'can', n: l.t, d: dstr_(l.t), t: (cn[l.ma] || l.ma) + ' · ' + l.w + ' kg', who: 'Theo dõi cân', amt: 0, cnt: 1, lines: l.gc ? [l.gc] : [] }); });
    wlCourses_().forEach(function (c) { add({ k: 'can', n: c.bd, d: dstr_(c.bd), t: (cn[c.ma] || c.ma) + ' · ' + (c.ten || 'Liệu trình'), who: 'Liệu trình ' + c.days + ' ngày', amt: 0, cnt: 1, lines: [] }); });
  } catch (e) {}
  out.sort(function (a, b) { return b.n - a.n || b.o - a.o; });
  return out.slice(0, 400);
}

var ACTIONS_ = {
  dash: { fn: dash_ },
  me: { fn: function (p, se) { return { name: se.name, role: se.role, cfg: cfg_() }; } },
  products: { fn: function () { return readProducts_(); } },
  stock: { fn: function () { return readStock_(); } },
  saveProduct: { write: true, fn: saveProduct_ },
  customers: { fn: readCust_ },
  saveCust: { write: true, fn: saveCust_ },
  stockCount: { write: true, fn: stockCount_ },
  custHistory: { fn: custHistory_ },
  sale: { write: true, fn: sale_ },
  loan: { write: true, fn: loan_ },
  purchase: { write: true, fn: purchase_ },
  openLoans: { fn: openLoans_ },
  returnLoan: { write: true, fn: returnLoan_ },
  listDocs: { fn: listDocs_ },
  getDoc: { fn: getDoc_ },
  scanSample: { admin: true, fn: scanSample_ },
  cleanSample: { admin: true, write: true, fn: cleanSample_ },
  archiveLoans: { admin: true, write: true, fn: archiveLoans_ },
  backup: { admin: true, fn: backup_ },
  addUser: { admin: true, write: true, fn: addUser_ },
  listUsers: { admin: true, fn: listUsers_ },
  setCfg: { admin: true, write: true, fn: setCfg_ },
  history: { fn: history_ },
  wlList: { fn: wlList_ },
  wlGet: { fn: wlGet_ },
  wlSave: { write: true, fn: wlSave_ },
  wlLog: { write: true, fn: wlLog_ },
  wlCourse: { write: true, fn: wlCourse_ },
  wlDelLog: { write: true, fn: wlDelLog_ },
  wlDel: { admin: true, write: true, fn: wlDel_ }
};
