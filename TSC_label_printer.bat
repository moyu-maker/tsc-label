<# :
@echo off
title TSC Label
set "TSC_SELF=%~f0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "iex ([IO.File]::ReadAllText($env:TSC_SELF,[Text.Encoding]::UTF8))"
if errorlevel 1 pause
exit /b
#>
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
public static class RawPrint {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  public class DocInfo { public string Name; public string Output; public string DataType; }
  [DllImport("winspool.drv", EntryPoint = "OpenPrinterW", CharSet = CharSet.Unicode, SetLastError = true)]
  static extern bool OpenPrinter(string name, out IntPtr h, IntPtr defaults);
  [DllImport("winspool.drv", SetLastError = true)]
  static extern bool ClosePrinter(IntPtr h);
  [DllImport("winspool.drv", EntryPoint = "StartDocPrinterW", CharSet = CharSet.Unicode, SetLastError = true)]
  static extern int StartDocPrinter(IntPtr h, int level, [In] DocInfo di);
  [DllImport("winspool.drv", SetLastError = true)]
  static extern bool EndDocPrinter(IntPtr h);
  [DllImport("winspool.drv", SetLastError = true)]
  static extern bool StartPagePrinter(IntPtr h);
  [DllImport("winspool.drv", SetLastError = true)]
  static extern bool EndPagePrinter(IntPtr h);
  [DllImport("winspool.drv", SetLastError = true)]
  static extern bool WritePrinter(IntPtr h, byte[] data, int count, out int written);
  static void Check(bool ok) { if (!ok) throw new Win32Exception(Marshal.GetLastWin32Error()); }
  public static void Send(string printer, byte[] data) {
    IntPtr h;
    Check(OpenPrinter(printer, out h, IntPtr.Zero));
    try {
      DocInfo di = new DocInfo();
      di.Name = "TSC label"; di.DataType = "RAW";
      Check(StartDocPrinter(h, 1, di) != 0);
      try {
        Check(StartPagePrinter(h));
        int n;
        Check(WritePrinter(h, data, data.Length, out n));
        if (n != data.Length) throw new Exception("Only " + n + " of " + data.Length + " bytes were sent");
        Check(EndPagePrinter(h));
      } finally { EndDocPrinter(h); }
    } finally { ClosePrinter(h); }
  }
}
'@

function Get-PrinterNames {
  Add-Type -AssemblyName System.Drawing
  @([System.Drawing.Printing.PrinterSettings]::InstalledPrinters | ForEach-Object { [string]$_ })
}
function Send-Reply($res, [int]$code, [string]$type, [string]$text) {
  $b = [Text.Encoding]::UTF8.GetBytes($text)
  $res.StatusCode = $code
  $res.ContentType = "$type; charset=utf-8"
  $res.Headers.Add('Cache-Control', 'no-store')
  $res.ContentLength64 = $b.Length
  $res.OutputStream.Write($b, 0, $b.Length)
  $res.Close()
}

$html = @'
<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>TSC 標籤列印</title>
<style>
:root{--ink:#1d2b2a;--mut:#566361;--line:#d0d7d4;--acc:#1f6f5c;--accd:#17574a;--soft:#e6f0ed;--bg:#f3f5f4;--bad:#a3312a}
*{box-sizing:border-box}
html,body{margin:0}
body{font:15px/1.5 "Microsoft JhengHei","PingFang TC","Noto Sans TC",Arial,sans-serif;color:var(--ink);background:var(--bg)}
button,input,select,textarea{font:inherit;color:inherit}
input,select,textarea{width:100%;padding:8px 10px;border:1px solid #9aa6a2;border-radius:6px;background:#fff}
input[type=checkbox]{width:20px;height:20px;margin:0;accent-color:var(--acc)}
input[type=range]{padding:0;border:0;background:none;accent-color:var(--acc)}
select,input:not([type=checkbox],[type=range],[type=file]){height:40px}
textarea{resize:vertical;display:block}
button{padding:8px 14px;border:1px solid #9aa6a2;border-radius:6px;background:#fff;cursor:pointer}
button:hover:not(:disabled){background:var(--soft)}
button:disabled{opacity:.45;cursor:default}
:focus-visible{outline:3px solid #7fb8a9;outline-offset:1px}
.pri{background:var(--acc);border-color:var(--acc);color:#fff;font-weight:700}
.pri:hover:not(:disabled){background:var(--accd)}
[hidden]{display:none!important}
header{background:#fff;border-bottom:1px solid var(--line)}
.bar{max-width:1160px;margin:0 auto;padding:12px 20px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
h1{font-size:20px;margin:0;margin-right:auto}
.bar label{display:flex;align-items:center;gap:8px;white-space:nowrap}
.bar select{width:240px}
#offline{background:var(--bad);color:#fff;padding:10px 20px;text-align:center}
nav{max-width:1160px;margin:16px auto 0;padding:0 20px;display:flex;gap:8px;flex-wrap:wrap}
nav button{padding:10px 20px;border-radius:999px}
nav button[aria-selected=true],nav button[aria-selected=true]:hover{background:var(--ink);border-color:var(--ink);color:#fff;font-weight:700}
main{max-width:1160px;margin:0 auto;padding:16px 20px 48px;display:grid;grid-template-columns:minmax(0,1fr) 344px;gap:20px;align-items:start}
.panel{background:#fff;border:1px solid var(--line);border-radius:10px}
.tools{display:flex;gap:8px;flex-wrap:wrap;padding:14px 16px}
.tools .end{margin-left:auto}
.item{display:grid;grid-template-columns:104px minmax(0,1fr) 78px auto auto;gap:12px;align-items:end;padding:12px 16px;border-top:1px solid var(--line)}
.item.on{background:var(--soft)}
.thumb{padding:0;width:104px;height:64px;border:1px solid #9aa6a2;border-radius:6px;overflow:hidden;background:#fff;align-self:center}
.item.on .thumb{border:2px solid var(--acc)}
.thumb canvas{display:block;width:100%;height:100%}
.fields{display:grid;gap:10px;align-items:end}
.f-full{grid-template-columns:1.1fr .9fr 1.2fr}
.item label>span,.set label>span{display:block;font-size:13px;color:var(--mut)}
.item .err{grid-column:2/-1;margin:-4px 0 0;font-size:13px;color:var(--bad)}
.name2{margin-top:6px}
.del{padding:8px 10px;color:var(--bad)}
.pic{display:flex;align-items:center;gap:10px;min-height:40px;word-break:break-all}
#drop{margin:0 16px 16px;padding:22px;border:2px dashed #9aa6a2;border-radius:10px;text-align:center;color:var(--mut)}
#drop.over{border-color:var(--acc);background:var(--soft)}
aside{position:sticky;top:16px;display:grid;gap:16px}
.view{padding:16px}
.stage{background:#dfe5e2;border-radius:8px;padding:16px}
#big{display:block;width:100%;image-rendering:pixelated;border-radius:8px;background:#fff}
.real{display:flex;align-items:center;gap:12px;margin:12px 0;font-size:13px;color:var(--mut)}
#small{width:25mm;height:15mm;flex:none;border:1px solid var(--line);border-radius:1mm;background:#fff}
#go{width:100%;padding:13px;font-size:17px}
#msg{margin:10px 0 0;min-height:22px}
#msg.bad{color:var(--bad);font-weight:700}
.set{padding:14px 16px}
.set h2,.set summary{font-size:16px;font-weight:700;margin:0}
.set summary{cursor:pointer}
.opts{display:grid;gap:12px;margin-top:12px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.slide{display:grid;grid-template-columns:1fr auto;align-items:center}
.slide input{grid-column:1/-1}
.slide output{font-size:13px}
.check{display:flex;align-items:center;gap:10px}
.set .check>span{font-size:15px;color:inherit}
.set label>.ends{display:flex;justify-content:space-between;font-size:13px;color:var(--mut)}
.hint{font-size:13px;color:var(--mut);margin:0}
dialog{width:min(620px,calc(100vw - 32px));border:0;border-radius:12px;padding:20px;color:inherit}
dialog::backdrop{background:rgba(20,30,28,.5)}
dialog h2{font-size:18px;margin:0 0 6px}
dialog textarea{height:180px;margin:12px 0 8px;font-family:Consolas,"Microsoft JhengHei",monospace;font-size:14px}
.acts{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}
.acts .end{margin-left:auto}
.badt{color:var(--bad)}
@media(max-width:900px){main{grid-template-columns:minmax(0,1fr)}aside{position:static;order:-1}}
@media(max-width:620px){.item{grid-template-columns:104px minmax(0,1fr) auto}.fields,.item .err{grid-column:1/-1;grid-row:2}.item .err{grid-row:3}.f-full{grid-template-columns:1fr 1fr}.one{grid-column:2;grid-row:1}.del{grid-column:3;grid-row:1}.q{grid-column:1/-1}.bar label,.bar select{width:100%}}
</style>
</head>
<body>
<div id="offline" role="alert" hidden>列印程式已關閉。請重新開啟 TSC_label_printer.bat，本頁會自動恢復。</div>
<header><div class="bar">
  <h1>TSC 標籤列印</h1>
  <label>打印機<select id="printer"></select></label>
</div></header>
<nav role="tablist" aria-label="標籤類型" id="tabs">
  <button role="tab" data-mode="full">商品條碼</button>
  <button role="tab" data-mode="price">純價錢</button>
  <button role="tab" data-mode="text">文字／Emoji</button>
  <button role="tab" data-mode="image">圖片</button>
</nav>
<main>
  <section class="panel" aria-label="標籤清單">
    <div class="tools">
      <button id="add">＋ 新增一行</button>
      <button id="openImport">匯入 Excel／CSV</button>
      <button id="clear" class="end">清空清單</button>
    </div>
    <div id="drop">把圖片拖到這裡、按 Ctrl+V 貼上，或 <button id="pick">選擇圖片</button><input type="file" id="files" accept="image/*" multiple hidden></div>
    <div id="list"></div>
  </section>
  <aside>
    <section class="panel view" aria-label="預覽及列印">
      <div class="stage"><canvas id="big" width="200" height="120"></canvas></div>
      <div class="real"><canvas id="small" width="200" height="120"></canvas><span id="cap"></span></div>
      <button class="pri" id="go">列印全部</button>
      <p id="msg" role="status"></p>
    </section>
    <section class="panel set">
      <h2>標籤樣式</h2>
      <div class="opts">
        <label data-for="full"><span>條碼大小</span><select id="size"><option value="S">細（建議）</option><option value="L">大</option></select></label>
        <label data-for="full price text"><span>字體</span><select id="pf"><option value="bold">粗體</option><option value="reg">標準</option><option value="light">幼體</option></select></label>
        <label class="slide" data-for="full"><span>價格字高</span><output></output><input type="range" id="ps" min="2" max="6" step="0.1"></label>
        <label class="slide" data-for="full"><span>條碼高度</span><output></output><input type="range" id="bh" min="2" max="7" step="0.1"></label>
        <label class="slide" data-for="price"><span>價格字高</span><output></output><input type="range" id="pp" min="3" max="12" step="0.5"></label>
        <label class="slide" data-for="text"><span>文字字高（上限）</span><output></output><input type="range" id="tx" min="2" max="14" step="0.5"></label>
        <label data-for="image"><span>圖片處理</span><select id="dm"><option value="dither">照片（用網點表現深淺）</option><option value="thresh">Logo 或線條圖（純黑白）</option></select></label>
        <label data-for="text image"><span id="thName">圖片深淺</span><input type="range" id="th" min="0" max="255" step="5"><span class="ends"><i style="font-style:normal">淺</i><i style="font-style:normal">深</i></span></label>
        <label class="check"><input type="checkbox" id="mark"><span>右上角加上記號 '</span></label>
      </div>
    </section>
    <details class="panel set" id="adv">
      <summary>打印機及位置設定</summary>
      <div class="opts">
        <label class="slide"><span>列印濃度</span><output></output><input type="range" id="density" min="0" max="15" step="1"></label>
        <div class="two">
          <label><span>左右移動 mm（＋向右）</span><input type="number" id="ox" step="0.25" min="-10" max="10"></label>
          <label><span>上下移動 mm（＋向下）</span><input type="number" id="oy" step="0.25" min="-10" max="10"></label>
          <label><span>標籤間距 mm</span><input type="number" id="gap" step="0.5" min="0" max="25"></label>
          <label><span>開頭空走標籤數</span><input type="number" id="lead" step="1" min="0" max="3"></label>
        </div>
        <label class="check"><input type="checkbox" id="flip"><span>上下倒轉列印</span></label>
        <button id="calib">列印定位標籤（2 張）</button>
        <p class="hint">方框應貼齊標籤四邊。如有偏差，用上面的左右、上下移動調整。</p>
        <button id="reset">恢復預設設定</button>
      </div>
    </details>
  </aside>
</main>
<dialog id="dlg" aria-labelledby="dlgT">
  <h2 id="dlgT">匯入 Excel／CSV</h2>
  <p class="hint">在 Excel 選取四欄：商品、價格、編號、數量，複製後貼在下面。編號留空會自動產生，數量留空當作 1 張。</p>
  <textarea id="paste" aria-label="貼上的資料" placeholder="Cloth&#9;150&#9;CL150&#9;20&#10;Zakka&#9;250&#9;&#9;10"></textarea>
  <button id="csvBtn">選擇 CSV 檔案</button><input type="file" id="csv" accept=".csv,.txt" hidden>
  <p id="impInfo" class="hint" style="margin-top:10px;min-height:20px"></p>
  <div class="acts"><button id="impRep" class="pri" disabled>取代現有清單</button><button id="impAdd" disabled>加到清單後面</button><button id="impNo" class="end">取消</button></div>
</dialog>
<script>
const TOKEN="__TOKEN__", W=200, H=120, KEY="tsc-label-v3";
const $=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));

/* ---------- Code 128 ---------- */
const PAT="212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 221312 231212 112232 122132 122231 113222 123122 123221 223211 221132 221231 213212 223112 312131 311222 321122 321221 312212 322112 322211 212123 212321 232121 111323 131123 131321 112313 132113 132311 211313 231113 231311 112133 112331 132131 113123 113321 133121 313121 211331 231131 213113 213311 213131 311123 311321 331121 312113 312311 332111 314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 112412 122114 122411 142112 142211 241211 221114 413111 241112 134111 111242 121142 121241 114212 124112 124211 411212 421112 421211 212141 214121 412121 111143 111341 131141 114113 114311 411113 411311 113141 114131 311141 411131 211412 211214 211232 2331112".split(" ");
function code128(t){
  let v;
  if(/^\d{4,}$/.test(t)&&t.length%2===0){v=[105];for(let i=0;i<t.length;i+=2)v.push(+t.slice(i,i+2))}
  else v=[104,...[...t].map(c=>c.charCodeAt(0)-32)];
  v.push(v.reduce((a,x,i)=>a+(i?i*x:x),0)%103,106);
  return v.map(i=>PAT[i]).join("").split("").map(Number);
}

/* ---------- 資料及設定 ---------- */
const DEF={mode:"full",size:"S",pf:"bold",ps:4.6,bh:5,pp:7,tx:8,dm:"dither",th:140,mark:false,density:8,ox:0,oy:0,gap:6,lead:0,flip:false,printer:""};
let S={...DEF}, uid=0, sel={goods:0,text:0,image:0};
const L={goods:[{name:"Cloth",price:150,code:"",qty:1}],text:[{text:"",qty:1}],image:[]};
const listKey=()=>S.mode==="text"?"text":S.mode==="image"?"image":"goods";
const rows=()=>L[listKey()];
function load(){
  try{const d=JSON.parse(localStorage.getItem(KEY));if(d){Object.assign(S,d.S);for(const k in L)if(Array.isArray(d.L?.[k]))L[k]=d.L[k]}}catch(e){}
  for(const k in L)L[k].forEach(r=>r.id=++uid);
  L.image.forEach(loadPic);
}
let saveT;
function save(){clearTimeout(saveT);saveT=setTimeout(saveNow,250)}
function saveNow(){
  const strip=l=>l.map(({id,_im,...r})=>r);
  const pack=img=>JSON.stringify({S,L:{goods:strip(L.goods),text:strip(L.text),image:img}});
  try{localStorage.setItem(KEY,pack(strip(L.image)))}catch(e){try{localStorage.setItem(KEY,pack([]))}catch(x){}}
}
const PREFIX={Cloth:"CL",Zakka:"ZK"};
const prefixOf=n=>PREFIX[n]||(String(n||"").match(/[A-Za-z]/g)||[]).slice(0,2).join("").toUpperCase()||"XX";
const autoCode=r=>String(r.code||"").trim()||prefixOf(r.name)+String(r.price??"").replace(/\D/g,"").padStart(3,"0");
const isCustom=r=>!!r.custom||(r.name!=="Cloth"&&r.name!=="Zakka");
const qtyOf=r=>Math.max(0,Math.min(999,Math.floor(+r.qty)||0));

/* ---------- 把標籤畫成 200 × 120 點（25 × 15 mm，8 點 = 1 mm） ---------- */
const FAM="'Segoe UI','Microsoft JhengHei','PingFang TC','Noto Sans TC',Arial,'Segoe UI Emoji','Apple Color Emoji','Noto Color Emoji',sans-serif";
const mk=(w,h)=>{const c=document.createElement("canvas");c.width=w;c.height=h;return c};
const priceFont=px=>S.pf==="light"?`300 ${px}px 'Segoe UI','Helvetica Neue',Arial,sans-serif`:S.pf==="reg"?`400 ${px}px Arial,sans-serif`:`900 ${px}px 'Arial Black',Arial,sans-serif`;
const nameFont=px=>`700 ${px}px Arial,'Microsoft JhengHei','Noto Sans TC',sans-serif`;
const CAP=.716;
function white(){const c=mk(W,H),g=c.getContext("2d",{willReadFrequently:true});g.fillStyle="#fff";g.fillRect(0,0,W,H);g.fillStyle="#000";return g}
const wide=(g,f,t)=>{g.font=f;return g.measureText(t).width};
function toBits(g,limit=128){const d=g.getImageData(0,0,W,H).data,b=new Uint8Array(W*H);for(let i=0;i<b.length;i++)b[i]=.299*d[i*4]+.587*d[i*4+1]+.114*d[i*4+2]<limit?1:0;return b}
function barInfo(code){
  const bars=code128(code),n=bars.reduce((a,b)=>a+b,0),m=S.size==="L"&&n*2<=184?2:1;
  return {bars,m,dots:n*m,cut:S.size==="L"&&m===1};
}
function drawFull(r){
  const g=white(),code=autoCode(r),{bars,m,dots}=barInfo(code),fs=S.ps*8,cap=fs*CAP,room=S.mark?160:188;
  const bh=Math.round(Math.min(S.bh*8,114-cap-25)),top=(H-(cap+7+bh+18))/2,base=top+cap;
  const name=String(r.name||""),price=String(r.price),wp=wide(g,priceFont(fs),price),wd=wide(g,priceFont(fs/2),"$");
  let nf=17,wn;while((wn=name?wide(g,nameFont(nf),name)+6:0)+wd+1+wp>room&&nf>12)nf-=.5;
  const sum=wn+wd+1+wp,k=Math.min(1,room/sum);
  g.save();g.translate((W-sum*k)/2,0);g.scale(k,1);
  g.font=nameFont(nf);g.fillText(name,0,base);
  g.font=priceFont(fs/2);g.fillText("$",wn,top+cap/2);
  g.font=priceFont(fs);g.fillText(price,wn+wd+1,base);g.restore();
  let x=Math.floor((W-dots)/2);const y=Math.round(base+7);
  bars.forEach((n,i)=>{if(i%2===0)g.fillRect(x,y,n*m,bh);x+=n*m});
  g.font=nameFont(17);g.textAlign="center";g.fillText(code,W/2,y+bh+18);g.textAlign="left";
  return g;
}
function drawPrice(r){
  const g=white(),p=String(r.price);let fs=S.pp*8;
  const w=()=>wide(g,priceFont(fs/2),"$")+fs*.03+wide(g,priceFont(fs),p);
  const room=S.mark?160:184;if(w()>room)fs*=room/w();
  const cap=fs*CAP,wd=wide(g,priceFont(fs/2),"$"),x=(W-w())/2,top=(H-cap)/2;
  g.font=priceFont(fs/2);g.fillText("$",x,top+cap/2);
  g.font=priceFont(fs);g.fillText(p,x+wd+fs*.03,top+cap);
  return g;
}
const EMO=/(\p{Extended_Pictographic}(?:\uFE0F|[\u{1F3FB}-\u{1F3FF}]|\u200D\p{Extended_Pictographic}\uFE0F?)*)/gu;
const segs=l=>l.split(EMO).map((t,i)=>({t,emoji:i%2===1&&!(t.length===1&&t.codePointAt(0)<0x1F000)})).filter(x=>x.t);
function textCanvas(text){
  const k=4,w=W*k,h=H*k,c=mk(w,h),g=c.getContext("2d"),e=mk(w,h).getContext("2d");
  g.fillStyle="#fff";g.fillRect(0,0,w,h);
  const lines=String(text).split("\n").map(segs),wt=S.pf==="light"?300:S.pf==="reg"?400:700;
  let size=S.tx*8*k;
  const setF=()=>{g.font=e.font=`${wt} ${size}px ${FAM}`},lw=l=>l.reduce((a,x)=>a+g.measureText(x.t).width,0),widest=()=>{setF();return Math.max(...lines.map(lw))};
  while(size>6*k&&(widest()>w-16*k||lines.length*size*1.2>h-8*k))size*=.95;
  setF();g.fillStyle=e.fillStyle="#000";g.textBaseline=e.textBaseline="middle";
  const lh=size*1.2,y0=h/2-(lines.length-1)*lh/2;
  lines.forEach((l,i)=>{let x=(w-lw(l))/2;l.forEach(s=>{(s.emoji?e:g).fillText(s.t,x,y0+i*lh);x+=g.measureText(s.t).width})});
  // 熱感紙只有黑白：emoji 改成外框線加上較深的部分
  const ed=e.getImageData(0,0,w,h).data,mask=new Uint8Array(w*h);let any=false;
  for(let i=0;i<w*h;i++)if(ed[i*4+3]>=128){mask[i]=1;any=true}
  if(any){
    const r=Math.round(1.4*k),tmp=new Uint8Array(w*h),er=new Uint8Array(w*h);
    for(let y=0;y<h;y++)for(let x=0;x<w;x++){let m=mask[y*w+x];for(let d=-r;d<=r&&m;d++){const q=x+d;if(q<0||q>=w||!mask[y*w+q])m=0}tmp[y*w+x]=m}
    for(let y=0;y<h;y++)for(let x=0;x<w;x++){let m=tmp[y*w+x];for(let d=-r;d<=r&&m;d++){const q=y+d;if(q<0||q>=h||!tmp[q*w+x])m=0}er[y*w+x]=m}
    const gd=g.getImageData(0,0,w,h),p=gd.data;
    for(let i=0;i<w*h;i++)if(mask[i]){
      const a=ed[i*4+3]/255,n=255*(1-a),lum=.299*(ed[i*4]*a+n)+.587*(ed[i*4+1]*a+n)+.114*(ed[i*4+2]*a+n),v=!er[i]||lum<S.th?0:255;
      p[i*4]=p[i*4+1]=p[i*4+2]=v;p[i*4+3]=255;
    }
    g.putImageData(gd,0,0);
  }
  const o=white();o.imageSmoothingQuality="high";o.drawImage(c,0,0,W,H);return o;
}
function picBits(im){
  const g=white(),s=Math.min((W-4)/im.width,(H-4)/im.height),w=im.width*s,h=im.height*s;
  g.imageSmoothingQuality="high";g.drawImage(im,(W-w)/2,(H-h)/2,w,h);
  if(S.dm!=="dither")return toBits(g,S.th);
  const d=g.getImageData(0,0,W,H).data,v=new Float32Array(W*H),b=new Uint8Array(W*H),adj=128-S.th;
  for(let i=0;i<v.length;i++){const l=.299*d[i*4]+.587*d[i*4+1]+.114*d[i*4+2];v[i]=l>=254?255:Math.max(0,Math.min(255,l+adj))}
  for(let y=0;y<H;y++)for(let x=0;x<W;x++){
    const i=y*W+x,n=v[i]<128?0:255,e=v[i]-n;b[i]=n?0:1;
    if(x+1<W)v[i+1]+=e*7/16;
    if(y+1<H){if(x)v[i+W-1]+=e*3/16;v[i+W]+=e*5/16;if(x+1<W)v[i+W+1]+=e/16}
  }
  return b;
}
function finish(b,mark){
  if(mark){const g=white();g.font="700 48px Arial,sans-serif";g.textAlign="right";g.fillText("'",W-9.6,44);toBits(g).forEach((v,i)=>{if(v)b[i]=1})}
  const dx=Math.round(S.ox*8),dy=Math.round(S.oy*8);if(!dx&&!dy)return b;
  const o=new Uint8Array(W*H);
  for(let y=0;y<H;y++)for(let x=0;x<W;x++){const u=x-dx,v=y-dy;if(u>=0&&u<W&&v>=0&&v<H)o[y*W+x]=b[v*W+u]}
  return o;
}
function check(r){ // 回傳 {empty} 或 {err} 或 {}
  if(S.mode==="text")return String(r.text||"").trim()?{}:{empty:"未輸入文字，不會列印"};
  if(S.mode==="image")return r._im?{}:{empty:"圖片未準備好，不會列印"};
  if(r.price===""||r.price==null)return {empty:"未填價格，不會列印"};
  if(S.mode==="price")return {};
  const c=autoCode(r);
  if(!/^[\x20-\x7e]+$/.test(c))return {err:"編號只可用英文字母、數字及半形符號"};
  if(barInfo(c).dots>180)return {err:"編號太長，條碼放不下，請縮短"};
  const pad=(W-barInfo(c).dots)/2,sh=Math.abs(S.ox*8);
  if(sh>pad)return {err:"左右移動太多，條碼會超出標籤"};
  return {};
}
const cache=new Map();
function bits(r){
  const c=check(r);if(c.empty||c.err)return null;
  const k=JSON.stringify([S.mode,S.size,S.pf,S.ps,S.bh,S.pp,S.tx,S.dm,S.th,S.mark,S.ox,S.oy,S.mode==="image"?r.id:[r.name,r.price,r.code,r.text]]);
  if(!cache.has(k)){
    if(cache.size>400)cache.clear();
    cache.set(k,finish(S.mode==="image"?picBits(r._im):toBits(S.mode==="full"?drawFull(r):S.mode==="price"?drawPrice(r):textCanvas(r.text)),S.mark));
  }
  return cache.get(k);
}
function show(cv,b){
  const g=cv.getContext("2d"),d=g.createImageData(W,H);
  for(let i=0;i<W*H;i++){const v=b&&b[i]?0:255;d.data[i*4]=d.data[i*4+1]=d.data[i*4+2]=v;d.data[i*4+3]=255}
  g.putImageData(d,0,0);
}

/* ---------- 清單 ---------- */
function fields(r){
  if(S.mode==="text")return `<div class="fields"><label><span>文字（按 Enter 換行）</span><textarea data-k="text" rows="2">${esc(r.text)}</textarea></label></div>`;
  if(S.mode==="image")return `<div class="fields"><div class="pic"><span>${esc(r.imgName||"圖片")}</span></div></div>`;
  const price=`<label><span>價格 HK$</span><input data-k="price" type="number" min="0" step="any" value="${esc(r.price)}"></label>`;
  if(S.mode==="price")return `<div class="fields">${price}</div>`;
  const c=isCustom(r),o=(v,t,on)=>`<option value="${v}"${on?" selected":""}>${t}</option>`;
  return `<div class="fields f-full"><label><span>商品</span><select data-type>${o("Cloth","Cloth",!c&&r.name==="Cloth")}${o("Zakka","Zakka",!c&&r.name==="Zakka")}${o("custom","自訂",c)}</select>${c?`<input class="name2" data-k="name" aria-label="商品名稱" placeholder="商品名稱" value="${esc(r.name)}">`:""}</label>${price}<label><span>編號（留空自動產生）</span><input data-k="code" value="${esc(r.code)}" placeholder="${esc(autoCode({...r,code:""}))}"></label></div>`;
}
function renderList(){
  $("list").innerHTML=rows().map((r,i)=>`<div class="item" data-id="${r.id}"><button class="thumb" aria-label="預覽第 ${i+1} 行"><canvas width="200" height="120"></canvas></button>${fields(r)}<label class="q"><span>數量</span><input data-k="qty" type="number" min="0" max="999" step="1" value="${esc(r.qty)}"></label><button class="one" title="只列印這一款">列印</button><button class="del" aria-label="刪除第 ${i+1} 行">✕</button><p class="err" hidden></p></div>`).join("");
  refresh();
}
const find=id=>rows().find(r=>r.id===+id);
function current(){const l=rows(),k=listKey();return l.find(r=>r.id===sel[k])||l[0]}
function refresh(){
  const cur=current();let n=0,kinds=0,bad=false;
  document.querySelectorAll(".item").forEach(el=>{
    const r=find(el.dataset.id),c=check(r),p=el.querySelector(".err"),q=qtyOf(r);
    show(el.querySelector("canvas"),bits(r));el.classList.toggle("on",r===cur);
    p.hidden=!c.err;p.textContent=c.err||"";
    el.querySelector(".one").disabled=!!(c.err||c.empty||!q);
    if(c.err)bad=true;else if(!c.empty&&q){n+=q;kinds++}
  });
  const b=cur&&bits(cur);show($("big"),b);show($("small"),b);
  const c=cur?check(cur):{empty:S.mode==="image"?"未加入圖片":"清單沒有標籤"};
  let cap=c.err||c.empty||"實際大小（25 × 15 mm）";
  if(!c.err&&!c.empty&&S.mode==="full"){const i=barInfo(autoCode(cur));cap+=`，條碼闊 ${(i.dots/8).toFixed(1)} mm`;if(i.cut)cap+="。編號較長，已自動改用細條碼"}
  $("cap").textContent=cap;
  $("go").textContent=n?`列印全部（${kinds} 款，共 ${n} 張）`:"列印全部";$("go").disabled=!n||bad||!$("printer").value;
  save();
}
function setMode(m){
  S.mode=m;document.querySelectorAll("#tabs button").forEach(b=>{const on=b.dataset.mode===m;b.setAttribute("aria-selected",on);b.tabIndex=on?0:-1});
  document.querySelectorAll("[data-for]").forEach(e=>e.hidden=!e.dataset.for.split(" ").includes(m));
  $("thName").textContent=m==="text"?"Emoji 深淺":"圖片深淺";
  $("drop").hidden=$("add").hidden=false;$("drop").hidden=m!=="image";$("add").hidden=m==="image";$("openImport").hidden=m==="text"||m==="image";
  say("");renderList();
}
function addRow(){
  const l=rows(),last=l[l.length-1];
  const r=S.mode==="text"?{text:"",qty:1}:{name:last?.name??"Cloth",custom:last?.custom,price:"",code:"",qty:1};
  r.id=++uid;l.push(r);sel[listKey()]=r.id;renderList();
  document.querySelector(`.item[data-id="${r.id}"] [data-k="${S.mode==="text"?"text":"price"}"]`).focus();
}
$("tabs").onclick=e=>{const m=e.target.dataset.mode;if(m)setMode(m)};
$("tabs").onkeydown=e=>{const b=[...$("tabs").children],i=b.indexOf(document.activeElement),d=e.key==="ArrowRight"?1:e.key==="ArrowLeft"?-1:0;if(d){const t=b[(i+d+b.length)%b.length];setMode(t.dataset.mode);t.focus()}};
$("add").onclick=addRow;
$("clear").onclick=()=>{const l=rows();if(!l.length||(l.length>1&&!confirm(`清空清單內 ${l.length} 行？`)))return;l.length=0;if(S.mode!=="image")addRow();else renderList()};
$("list").addEventListener("focusin",e=>{const el=e.target.closest(".item");if(el&&!e.target.matches(".del")&&sel[listKey()]!==+el.dataset.id){sel[listKey()]=+el.dataset.id;refresh()}});
$("list").addEventListener("input",e=>{
  const el=e.target.closest(".item"),k=e.target.dataset.k;if(!k)return;
  const r=find(el.dataset.id);r[k]=k==="price"||k==="qty"?(e.target.value===""?"":+e.target.value):e.target.value;
  const c=el.querySelector('[data-k="code"]');if(c)c.placeholder=autoCode({...r,code:""});
  refresh();
});
$("list").addEventListener("change",e=>{
  if(!e.target.matches("[data-type]"))return;const el=e.target.closest(".item"),r=find(el.dataset.id),v=e.target.value;
  r.custom=v==="custom";r.name=r.custom?"":v;renderList();
  document.querySelector(`.item[data-id="${r.id}"] ${r.custom?".name2":"[data-type]"}`).focus();
});
$("list").addEventListener("keydown",e=>{if(e.key==="Enter"&&e.target.matches("input")){e.preventDefault();const l=rows();if(+e.target.closest(".item").dataset.id===l[l.length-1].id)addRow();else e.target.closest(".item").nextElementSibling.querySelector(`[data-k="${e.target.dataset.k}"]`)?.focus()}});
$("list").addEventListener("click",e=>{
  const el=e.target.closest(".item");if(!el)return;const l=rows(),r=find(el.dataset.id);
  if(e.target.matches(".del")){l.splice(l.indexOf(r),1);if(!l.length&&S.mode!=="image")addRow();else renderList()}
  else if(e.target.matches(".one"))print([r]);
  else if(e.target.closest(".thumb")){sel[listKey()]=r.id;refresh()}
});

/* ---------- 圖片 ---------- */
function loadPic(r){const im=new Image();im.onload=()=>{r._im=im;if(S.mode==="image")refresh()};im.src=r.src}
function addPics(files){
  const f=[...files].filter(x=>x.type.startsWith("image/"));if(!f.length)return;
  if(S.mode!=="image")setMode("image");
  f.forEach(file=>{
    const url=URL.createObjectURL(file),im=new Image();
    im.onload=()=>{ // 縮成標籤兩倍大小，方便記住
      const s=Math.min(1,W*2/im.width,H*2/im.height),c=mk(Math.max(1,Math.round(im.width*s)),Math.max(1,Math.round(im.height*s))),g=c.getContext("2d");
      g.fillStyle="#fff";g.fillRect(0,0,c.width,c.height);g.imageSmoothingQuality="high";g.drawImage(im,0,0,c.width,c.height);URL.revokeObjectURL(url);
      const r={id:++uid,src:c.toDataURL("image/png"),imgName:file.name||"貼上的圖片",qty:1};L.image.push(r);sel.image=r.id;loadPic(r);renderList();
    };
    im.onerror=()=>{URL.revokeObjectURL(url);say(`無法讀取圖片：${file.name}`,true)};
    im.src=url;
  });
}
$("pick").onclick=()=>$("files").click();
$("files").onchange=e=>{addPics(e.target.files);e.target.value=""};
document.addEventListener("dragover",e=>{e.preventDefault();$("drop").classList.add("over")});
document.addEventListener("dragleave",e=>{if(!e.relatedTarget)$("drop").classList.remove("over")});
document.addEventListener("drop",e=>{e.preventDefault();$("drop").classList.remove("over");addPics(e.dataTransfer.files)});
document.addEventListener("paste",e=>{if(e.clipboardData.files.length&&!$("dlg").open){e.preventDefault();addPics(e.clipboardData.files)}});

/* ---------- 匯入 ---------- */
function cells(line){
  if(line.includes("\t"))return line.split("\t").map(x=>x.trim());
  const o=[];let q=false,c="";
  for(let i=0;i<line.length;i++){const h=line[i];if(h==='"'){if(q&&line[i+1]==='"'){c+='"';i++}else q=!q}else if(h===","&&!q){o.push(c.trim());c=""}else c+=h}
  o.push(c.trim());return o;
}
function normName(s){const t=(s||"").trim(),l=t.toLowerCase();return !t||l==="cloth"?{name:"Cloth"}:l==="zakka"?{name:"Zakka"}:{name:t,custom:true}}
let imp=[];
function parseImport(){
  const bad=[];imp=[];
  $("paste").value.replace(/^\uFEFF/,"").split(/\r?\n/).forEach((l,i)=>{
    if(!l.trim())return;
    const [n,p="",c="",q=""]=cells(l),t=p.replace(/^\s*(HK)?\$?\s*/i,"").replace(/,/g,"");
    if(!/\d/.test(p)&&!imp.length&&!bad.length)return; // 標題列
    const qty=q===""?1:Number(q);
    if(!/^\d+(\.\d+)?$/.test(t)||!Number.isInteger(qty)||qty<1||qty>999)bad.push(i+1);else imp.push({...normName(n),price:+t,code:c,qty});
  });
  const s=imp.reduce((a,r)=>a+r.qty,0),b=$("impInfo");
  b.className="hint"+(bad.length?" badt":"");
  b.textContent=bad.length?`第 ${bad.slice(0,8).join("、")}${bad.length>8?" 等":""} 行的價格或數量有問題，請先修正。`:s?`找到 ${imp.length} 款，共 ${s} 張。`:"";
  $("impRep").disabled=$("impAdd").disabled=!s||bad.length>0;
}
$("openImport").onclick=()=>{$("paste").value="";parseImport();$("dlg").showModal();$("paste").focus()};
$("paste").oninput=parseImport;$("impNo").onclick=()=>$("dlg").close();
$("csvBtn").onclick=()=>$("csv").click();
$("csv").onchange=async e=>{const f=e.target.files[0];if(!f)return;const b=await f.arrayBuffer();let t;try{t=new TextDecoder("utf-8",{fatal:true}).decode(b)}catch(x){t=new TextDecoder("big5").decode(b)}$("paste").value=t;e.target.value="";parseImport()};
function apply(replace){const l=L.goods;imp.forEach(r=>r.id=++uid);if(replace)l.length=0;else for(let i=l.length-1;i>=0;i--)if(l[i].price==="")l.splice(i,1);l.push(...imp);sel.goods=imp[0].id;$("dlg").close();renderList()}
$("impRep").onclick=()=>apply(true);$("impAdd").onclick=()=>apply(false);

/* ---------- 設定 ---------- */
const SEL=["size","pf","dm"],CHK=["mark","flip"],NUM=["ps","bh","pp","tx","th","density","ox","oy","gap","lead"];
function fillSet(){
  SEL.forEach(k=>$(k).value=S[k]);CHK.forEach(k=>$(k).checked=S[k]);NUM.forEach(k=>$(k).value=S[k]);
  document.querySelectorAll(".slide").forEach(l=>{const i=l.querySelector("input");l.querySelector("output").textContent=i.id==="density"?i.value:(+i.value).toFixed(1)+" mm"});
}
let raf;
document.addEventListener("input",e=>{
  const k=e.target.id;
  if(SEL.includes(k))S[k]=e.target.value;else if(CHK.includes(k))S[k]=e.target.checked;
  else if(NUM.includes(k)){const v=parseFloat(e.target.value);if(!Number.isFinite(v))return;S[k]=Math.min(+e.target.max,Math.max(+e.target.min,v));if(k==="lead")S[k]=Math.round(S[k]);
    const o=e.target.closest(".slide")?.querySelector("output");if(o)o.textContent=k==="density"?S[k]:S[k].toFixed(1)+" mm"}
  else return;
  cancelAnimationFrame(raf);raf=requestAnimationFrame(refresh);
});
document.addEventListener("change",e=>{if(NUM.includes(e.target.id))e.target.value=S[e.target.id]});
$("reset").onclick=()=>{if(!confirm("把樣式、位置及打印機設定恢復為預設值？清單不會改變。"))return;S={...DEF,mode:S.mode,printer:S.printer};fillSet();refresh()};

/* ---------- 直接送到打印機（TSPL） ---------- */
const enc=new TextEncoder();
function pack(b){const o=new Uint8Array(W/8*H).fill(255);for(let i=0;i<b.length;i++)if(b[i])o[i>>3]&=~(128>>(i&7));return o}
function job(list){
  const p=[enc.encode(`\r\nSIZE 25 mm,15 mm\r\nGAP ${S.gap} mm,0 mm\r\nSPEED 2\r\nDENSITY ${S.density}\r\nDIRECTION ${S.flip?1:0}\r\nREFERENCE 0,0\r\n`)];
  if(S.lead)p.push(enc.encode(`CLS\r\nPRINT 1,${S.lead}\r\n`));
  for(const x of list)p.push(enc.encode(`CLS\r\nBITMAP 0,0,${W/8},${H},0,`),pack(x.b),enc.encode(`\r\nPRINT 1,${x.n}\r\n`));
  return new Blob(p);
}
function say(t,bad){$("msg").textContent=t;$("msg").className=bad?"bad":""}
let busy=false;
async function send(list){
  const n=list.reduce((a,x)=>a+x.n,0),p=$("printer").value;
  if(busy)return;if(!p){say("請先選擇打印機。",true);return}
  if(n>50&&!confirm(`即將列印 ${n} 張標籤，確定？`))return;
  busy=true;say("正在傳送…");
  try{
    const r=await fetch("/print",{method:"POST",headers:{"X-Token":TOKEN,"X-Printer":btoa(String.fromCharCode(...enc.encode(p)))},body:job(list)});
    const t=await r.text();if(!r.ok)throw new Error(t);say(`已送出 ${n} 張到打印機。`);
  }catch(e){if(e instanceof TypeError){offline(true);say("未能送出，列印程式沒有回應。",true)}else say("打印機沒有接收："+e.message,true)}
  busy=false;
}
function print(list){send(list.filter(r=>bits(r)&&qtyOf(r)).map(r=>({b:bits(r),n:qtyOf(r)})))}
$("go").onclick=()=>print(rows());
$("calib").onclick=()=>{
  const g=white();g.fillRect(0,0,W,2);g.fillRect(0,H-2,W,2);g.fillRect(0,0,2,H);g.fillRect(W-2,0,2,H);g.fillRect(W/2,0,1,H);g.fillRect(0,H/2,W,1);
  const t=(s,x,y,a)=>{g.font=nameFont(18);g.textAlign=a;const w=g.measureText(s).width;g.fillStyle="#fff";g.fillRect(a==="center"?x-w/2-3:a==="left"?x-2:x-w-2,y-16,w+5,20);g.fillStyle="#000";g.fillText(s,x,y)};
  t("▲ 上",W/2,24,"center");t("左",10,H/2+6,"left");t("右",W-10,H/2+6,"right");
  send([{b:finish(toBits(g),false),n:2}]);
};

/* ---------- 連線 ---------- */
function offline(v){$("offline").hidden=!v}
async function ping(){try{const r=await fetch("/ping",{headers:{"X-Token":TOKEN},cache:"no-store"});if(r.status===403){saveNow();location.reload();return}offline(false)}catch(e){offline(true)}}
setInterval(ping,5000);
$("printer").onchange=()=>{S.printer=$("printer").value;say("");refresh()};
fetch("/printers",{headers:{"X-Token":TOKEN}}).then(r=>r.json()).then(a=>{
  a.forEach(n=>$("printer").add(new Option(n,n)));
  const t=a.find(n=>n===S.printer)||a.find(n=>/TDP-?225/i.test(n))||a.find(n=>/TSC|TDP/i.test(n));
  if(t)$("printer").value=t;else{$("printer").selectedIndex=-1;say("找不到 TSC 打印機，請在右上角自行選擇。",true)}
  refresh();
}).catch(()=>say("讀不到打印機清單，請重新開啟 TSC_label_printer.bat。",true));
addEventListener("pagehide",saveNow);
load();fillSet();setMode(["full","price","text","image"].includes(S.mode)?S.mode:"full");
</script>
</body>
</html>
'@
$token = [guid]::NewGuid().ToString('N')
$html = $html.Replace('__TOKEN__', $token)

$listener = $null
foreach ($port in 8731..8740) {
  $l = New-Object System.Net.HttpListener
  $l.Prefixes.Add("http://localhost:$port/")
  try { $l.Start(); $listener = $l; break } catch { $last = $_; $l.Close() }
  # Already running: just show that page again.
  try {
    $wc = New-Object System.Net.WebClient
    if ($wc.DownloadString("http://localhost:$port/whoami") -eq 'tsc-label-v3') { Start-Process "http://localhost:$port/"; exit 0 }
  } catch { }
}
if (-not $listener) { throw $last }

$url = "http://localhost:$port/"
Write-Host ''
Write-Host "  TSC label tool: $url"
Write-Host '  標籤工具運行中，列印期間請勿關閉此視窗。'
Write-Host '  Keep this window open while printing. Close it when done.'
Write-Host ''
Start-Process $url

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $req = $ctx.Request
  $res = $ctx.Response
  try {
    $path = $req.Url.AbsolutePath
    if ($path -eq '/' -and $req.HttpMethod -eq 'GET') { Send-Reply $res 200 'text/html' $html; continue }
    if ($path -eq '/whoami') { Send-Reply $res 200 'text/plain' 'tsc-label-v3'; continue }
    if ($path -eq '/favicon.ico') { Send-Reply $res 404 'text/plain' ''; continue }
    if ($req.Headers['X-Token'] -ne $token) { Send-Reply $res 403 'text/plain' '請重新整理頁面。'; continue }
    if ($path -eq '/ping') { Send-Reply $res 200 'text/plain' 'ok'; continue }
    if ($path -eq '/printers') {
      $names = @(Get-PrinterNames)
      Send-Reply $res 200 'application/json' (ConvertTo-Json -InputObject $names -Compress)
      continue
    }
    if ($path -eq '/print' -and $req.HttpMethod -eq 'POST') {
      $printer = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($req.Headers['X-Printer']))
      $ms = New-Object System.IO.MemoryStream
      $req.InputStream.CopyTo($ms)
      [RawPrint]::Send($printer, $ms.ToArray())
      Write-Host ("  {0}  {1} bytes -> {2}" -f (Get-Date -Format 'HH:mm:ss'), $ms.Length, $printer)
      Send-Reply $res 200 'text/plain' 'ok'
      continue
    }
    Send-Reply $res 404 'text/plain' 'not found'
  } catch {
    $e = $_.Exception
    while ($e.InnerException) { $e = $e.InnerException }
    Write-Host "  Error: $($e.Message)"
    try { Send-Reply $res 500 'text/plain' $e.Message } catch { }
  }
}
