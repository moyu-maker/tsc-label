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
.item.wide{grid-template-columns:104px minmax(0,1fr) 78px auto auto auto}
.nm{overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}
#editor{padding:0 16px 16px;border-bottom:0}
.etools{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px}
.etools .end{margin-left:auto}
.desk{background:#dfe5e2;border-radius:8px;padding:24px;display:flex;justify-content:center}
#paper{position:relative;width:100%;max-width:640px;touch-action:none;cursor:move;user-select:none}
#ed{display:block;width:100%;image-rendering:pixelated;border-radius:10px;background:#fff}
#ebox{position:absolute;border:2px solid var(--acc);pointer-events:none}
#grip{position:absolute;right:-10px;bottom:-10px;width:20px;height:20px;border:3px solid #fff;border-radius:50%;background:var(--acc);box-shadow:0 0 0 1px var(--acc);pointer-events:auto;cursor:nwse-resize}
#guides i{position:absolute;background:#d1495b;pointer-events:none}
#guides .gv{top:0;bottom:0;width:1px}#guides .gh{left:0;right:0;height:1px}
#chips{display:flex;gap:6px;flex-wrap:wrap;margin:12px 0 8px}
#chips button{padding:4px 12px;border-radius:999px;font-size:14px}
[aria-pressed=true],[aria-pressed=true]:hover:not(:disabled){background:var(--ink);border-color:var(--ink);color:#fff}
.seg{display:flex;gap:6px}.seg button{flex:1;padding:6px 4px;height:40px}
.set .lab{display:block;font-size:13px;color:var(--mut)}
#ePos{display:grid;grid-template-columns:repeat(3,1fr);gap:4px}
#ePos button{height:32px;padding:0;font-size:13px}
#lib{width:min(880px,calc(100vw - 32px));max-height:calc(100vh - 48px)}
.libbar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:12px 0}
.libbar input[type=search]{flex:1;min-width:160px;width:auto}
#libTabs{display:flex;gap:8px}
#libGrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:14px;max-height:56vh;overflow:auto;padding:3px}
.card{border:1px solid var(--line);border-radius:10px;padding:8px;display:grid;gap:8px}
.card .use{padding:0;overflow:hidden;line-height:0}.card canvas{width:100%}
.card input{height:34px;font-size:14px}
.card div{display:flex;justify-content:space-between;align-items:center}.card small{color:var(--mut)}
.rm{padding:4px 10px;font-size:13px;color:var(--bad)}
@media(max-width:900px){main{grid-template-columns:minmax(0,1fr)}aside{position:static;order:-1}}
@media(max-width:900px){body[data-mode=text] aside{order:0}}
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
  <button role="tab" data-mode="text">文字設計</button>
  <button role="tab" data-mode="image">圖片</button>
</nav>
<main>
  <section class="panel" aria-label="標籤清單">
    <div class="tools">
      <button id="add">＋ 新增一行</button>
      <button id="openImport">匯入 Excel／CSV</button>
      <button id="openLib">圖庫</button>
      <button id="clear" class="end">清空清單</button>
    </div>
    <div id="drop">把圖片拖到這裡、按 Ctrl+V 貼上，或 <button id="pick">選擇圖片</button><input type="file" id="files" accept="image/*" multiple hidden></div>
    <div id="editor" hidden>
      <div class="etools">
        <button id="addText">＋ 文字</button><button id="addPic">＋ 圖片</button>
        <button id="dupEl">複製方塊</button><button id="delEl">刪除方塊</button><button id="dupLab">複製整張標籤</button>
        <button id="undo" class="end">復原</button><button id="redo">重做</button>
      </div>
      <div class="desk"><div id="paper" tabindex="0" role="application" aria-label="標籤編輯區"><canvas id="ed" width="200" height="120"></canvas><div id="guides"></div><div id="ebox" hidden><span id="grip"></span></div></div></div>
      <div id="chips" role="group" aria-label="標籤上的方塊"></div>
      <p class="hint" id="eHint"></p>
    </div>
    <div id="list"></div>
  </section>
  <aside>
    <section class="panel view" aria-label="預覽及列印">
      <div class="stage" data-for="full price image"><canvas id="big" width="200" height="120"></canvas></div>
      <div class="real"><canvas id="small" width="200" height="120"></canvas><span id="cap"></span></div>
      <button class="pri" id="go">列印全部</button>
      <p id="msg" role="status"></p>
    </section>
    <section class="panel set" id="props" data-for="text" hidden>
      <h2 id="propT">選取的文字</h2>
      <div class="opts">
        <label data-k2="text"><span>文字內容（按 Enter 換行）</span><textarea id="eText" rows="3"></textarea></label>
        <label data-k2="text"><span>字型</span><select id="eFont"></select></label>
        <label class="slide" data-k2="text"><span>字體大小</span><output id="eSizeO"></output><input type="range" id="eSize" min="1.5" max="14" step="0.125"></label>
        <p class="hint" id="eReal" data-k2="text" style="margin-top:-8px"></p>
        <label class="slide" data-k2="pic"><span>圖片闊度</span><output id="eWO"></output><input type="range" id="eW" min="16" max="200" step="1"></label>
        <label data-k2="pic"><span>圖片處理</span><select id="eDm"><option value="dither">照片（用網點表現深淺）</option><option value="thresh">Logo 或線條圖（純黑白）</option></select></label>
        <div class="two" data-k2="text">
          <div class="seg" role="group" aria-label="字體樣式"><button id="eB"><b>粗體</b></button><button id="eI"><i>斜體</i></button></div>
          <div class="seg" id="eAl" role="group" aria-label="多行對齊"><button data-v="left">靠左</button><button data-v="center">置中</button><button data-v="right">靠右</button></div>
        </div>
        <label data-k2="text"><span>底色</span><select id="eBg"><option value="">無</option><option value="box">黑底白字（貼着文字）</option><option value="bar">黑底白字（橫跨整張標籤）</option></select></label>
        <div class="two" data-k2="text">
          <label class="slide"><span>行距</span><output id="eLhO"></output><input type="range" id="eLh" min="0.8" max="2" step="0.05"></label>
          <label class="slide"><span>字距</span><output id="eLsO"></output><input type="range" id="eLs" min="-0.1" max="0.6" step="0.01"></label>
        </div>
        <label id="eThL"><span id="eThN">圖片深淺</span><input type="range" id="eTh" min="0" max="255" step="5"><span class="ends"><i style="font-style:normal">淺</i><i style="font-style:normal">深</i></span></label>
        <div><span class="lab">旋轉</span><div class="seg" id="eRot" role="group" aria-label="旋轉"><button data-v="0">0°</button><button data-v="90">90°</button><button data-v="180">180°</button><button data-v="270">270°</button></div></div>
        <div><span class="lab">放到標籤的位置</span><div id="ePos" role="group" aria-label="放到標籤的位置"><button data-p="0">左上</button><button data-p="1">上</button><button data-p="2">右上</button><button data-p="3">左</button><button data-p="4">正中</button><button data-p="5">右</button><button data-p="6">左下</button><button data-p="7">下</button><button data-p="8">右下</button></div></div>
        <div class="two"><label><span>距離左邊 mm</span><input type="number" id="eX" step="0.125"></label><label><span>距離頂部 mm</span><input type="number" id="eY" step="0.125"></label></div>
        <label class="check" data-k2="text"><input type="checkbox" id="eFit"><span>文字太長時自動縮小</span></label>
      </div>
    </section>
    <section class="panel set">
      <h2>標籤樣式</h2>
      <div class="opts">
        <label data-for="full"><span>條碼大小</span><select id="size"><option value="S">細（建議）</option><option value="L">大</option></select></label>
        <label data-for="full price"><span>字體</span><select id="pf"><option value="bold">粗體</option><option value="reg">標準</option><option value="light">幼體</option></select></label>
        <label class="slide" data-for="full"><span>價格字高</span><output></output><input type="range" id="ps" min="2" max="6" step="0.1"></label>
        <label class="slide" data-for="full"><span>條碼高度</span><output></output><input type="range" id="bh" min="2" max="7" step="0.1"></label>
        <label class="slide" data-for="price"><span>價格字高</span><output></output><input type="range" id="pp" min="3" max="12" step="0.5"></label>
        <label data-for="image"><span>選取圖片的處理方式</span><select id="iDm"><option value="dither">照片（用網點表現深淺）</option><option value="thresh">Logo 或線條圖（純黑白）</option></select></label>
        <label data-for="image"><span>選取圖片的深淺</span><input type="range" id="iTh" min="0" max="255" step="5"><span class="ends"><i style="font-style:normal">淺</i><i style="font-style:normal">深</i></span></label>
        <button id="toDesign" data-for="image">加文字或改大小（轉到文字設計）</button>
        <label data-for="text"><span>標籤外框</span><select id="frame"><option value="">無</option><option value="rect">直角框</option><option value="round">圓角框</option></select></label>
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
<dialog id="lib" aria-labelledby="libT">
  <h2 id="libT">圖庫</h2>
  <p class="hint">印過的圖片及文字設計會自動存到這部電腦。按預覽圖即可再用。</p>
  <div class="libbar"><div id="libTabs"><button data-kind="image">圖片</button><button data-kind="text">文字設計</button></div><button id="libPick">從電腦選擇圖片</button><input type="search" id="libQ" placeholder="搜尋名稱" aria-label="搜尋名稱"></div>
  <p class="hint" id="libNone" hidden></p>
  <div id="libGrid"></div>
  <div class="acts"><button id="libClose" class="end">關閉</button></div>
  <input type="file" id="elFile" accept="image/*" hidden>
</dialog>
<script>
const TOKEN="__TOKEN__", W=200, H=120, KEY="tsc-label-v3";
async function api(path,o={}){const x=await fetch(path,{cache:"no-store",...o,headers:{"X-Token":TOKEN,...o.headers}});if(!x.ok)throw new Error(await x.text());return x}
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
let ready=false,saveT,diskT;
async function load(){
  let a=null,d=null;
  try{a=JSON.parse(localStorage.getItem(KEY))}catch(e){}
  try{d=await (await api("/state")).json()}catch(e){}
  if(!a||(d&&(a.lite||(d.at||0)>=(a.at||0))))a=d||a; // 硬碟那份包括圖片，較完整
  if(a){Object.assign(S,a.S);for(const k in L)if(Array.isArray(a.L?.[k]))L[k]=a.L[k]}
  for(const k in L)L[k].forEach(r=>r.id=++uid);
  L.image.forEach(r=>{r.dm??=S.dm;r.th??=S.th;loadPic(r)});L.text.forEach(ensure);
  try{LIB=await (await api("/lib")).json()}catch(e){say("讀不到圖庫："+e.message,true)}
  try{const f=await (await api("/fonts")).json();if(f.length)FONTS=f.map(x=>x.split("\t"))}catch(e){}
  ready=true;
}
const pack0=lite=>JSON.stringify({at:Date.now(),lite,S,L:lite?{goods:L.goods,text:L.text.filter(r=>!r.els?.some(e=>e.k==="pic")),image:[]}:L},noU);
function save(){if(!ready)return;clearTimeout(saveT);saveT=setTimeout(saveNow,250);clearTimeout(diskT);diskT=setTimeout(()=>api("/state",{method:"POST",body:pack0(false)}).catch(()=>{}),900)}
function saveNow(){if(!ready)return;try{localStorage.setItem(KEY,pack0(false))}catch(e){try{localStorage.setItem(KEY,pack0(true))}catch(x){}}}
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
// 熱感紙只有黑白：emoji 改成外框線加上較深的部分
function drawEmoji(g,e,w,h,k,th){
  const ed=e.getImageData(0,0,w,h).data,mask=new Uint8Array(w*h);let x0=w,x1=-1,y0=h,y1=-1;
  for(let y=0;y<h;y++)for(let x=0;x<w;x++)if(ed[(y*w+x)*4+3]>=128){mask[y*w+x]=1;if(x<x0)x0=x;if(x>x1)x1=x;if(y<y0)y0=y;if(y>y1)y1=y}
  if(x1<0)return;
  const r=Math.round(1.4*k),tmp=new Uint8Array(w*h),er=new Uint8Array(w*h);
  for(let y=y0;y<=y1;y++)for(let x=x0;x<=x1;x++){let m=mask[y*w+x];for(let d=-r;d<=r&&m;d++){const q=x+d;if(q<0||q>=w||!mask[y*w+q])m=0}tmp[y*w+x]=m}
  for(let y=y0;y<=y1;y++)for(let x=x0;x<=x1;x++){let m=tmp[y*w+x];for(let d=-r;d<=r&&m;d++){const q=y+d;if(q<0||q>=h||!tmp[q*w+x])m=0}er[y*w+x]=m}
  const gd=g.getImageData(0,0,w,h),p=gd.data;
  for(let i=0;i<w*h;i++)if(mask[i]){
    const a=ed[i*4+3]/255,n=255*(1-a),lum=.299*(ed[i*4]*a+n)+.587*(ed[i*4+1]*a+n)+.114*(ed[i*4+2]*a+n),v=!er[i]||lum<th?0:255;
    p[i*4]=p[i*4+1]=p[i*4+2]=v;p[i*4+3]=255;
  }
  g.putImageData(gd,0,0);
}
function grayBits(g,w,h,dm,th){
  const d=g.getImageData(0,0,w,h).data,v=new Float32Array(w*h),b=new Uint8Array(w*h),adj=128-th;
  for(let i=0;i<v.length;i++)v[i]=.299*d[i*4]+.587*d[i*4+1]+.114*d[i*4+2];
  if(dm!=="dither"){for(let i=0;i<b.length;i++)b[i]=v[i]<th?1:0;return b}
  for(let i=0;i<v.length;i++)v[i]=v[i]>=254?255:Math.max(0,Math.min(255,v[i]+adj));
  for(let y=0;y<h;y++)for(let x=0;x<w;x++){
    const i=y*w+x,n=v[i]<128?0:255,e=v[i]-n;b[i]=n?0:1;
    if(x+1<w)v[i+1]+=e*7/16;
    if(y+1<h){if(x)v[i+w-1]+=e*3/16;v[i+w]+=e*5/16;if(x+1<w)v[i+w+1]+=e/16}
  }
  return b;
}
function picBits(im,dm,th){
  const g=white(),s=Math.min((W-4)/im.width,(H-4)/im.height),w=im.width*s,h=im.height*s;
  g.imageSmoothingQuality="high";g.drawImage(im,(W-w)/2,(H-h)/2,w,h);return grayBits(g,W,H,dm,th);
}
function finish(b,mark,still){
  if(mark){const g=white();g.font="700 48px Arial,sans-serif";g.textAlign="right";g.fillText("'",W-9.6,44);toBits(g).forEach((v,i)=>{if(v)b[i]=1})}
  const dx=Math.round(S.ox*8),dy=Math.round(S.oy*8);if(still||(!dx&&!dy))return b;
  const o=new Uint8Array(W*H);
  for(let y=0;y<H;y++)for(let x=0;x<W;x++){const u=x-dx,v=y-dy;if(u>=0&&u<W&&v>=0&&v<H)o[y*W+x]=b[v*W+u]}
  return o;
}
function check(r,mode=S.mode){ // 回傳 {empty} 或 {err} 或 {}
  if(mode==="text")return ensure(r).els.some(e=>e.k==="pic"||e.text.trim())?(r.els.some(e=>e.k==="pic"&&!picOf(e))?{empty:"圖片未準備好，不會列印"}:{}):{empty:"未輸入文字，不會列印"};
  if(mode==="image")return r._im?{}:{empty:"圖片未準備好，不會列印"};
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
  const k=JSON.stringify([S.mode,S.size,S.pf,S.ps,S.bh,S.pp,S.mark,S.ox,S.oy,S.mode==="image"?[r.id,r.dm,r.th]:S.mode==="text"?[r.id,r._v||0]:[r.name,r.price,r.code]]);
  if(!cache.has(k)){
    if(cache.size>400)cache.clear();
    cache.set(k,finish(S.mode==="image"?picBits(r._im,r.dm,r.th):S.mode==="text"?compose(r):toBits(S.mode==="full"?drawFull(r):drawPrice(r)),S.mark));
  }
  return cache.get(k);
}
function show(cv,b){
  const g=cv.getContext("2d"),d=g.createImageData(W,H);
  for(let i=0;i<W*H;i++){const v=b&&b[i]?0:255;d.data[i*4]=d.data[i*4+1]=d.data[i*4+2]=v;d.data[i*4+3]=255}
  g.putImageData(d,0,0);
}

/* ---------- 文字設計：每張標籤由多個文字／圖片方塊組成，座標以點計 ---------- */
const noU=(k,v)=>k[0]==="_"?undefined:v, copy=o=>JSON.parse(JSON.stringify(o,noU));
const rid=()=>Date.now().toString(36)+Math.random().toString(36).slice(2,7);
const newText=o=>({k:"text",text:"",font:"",size:8,b:true,i:false,al:"center",lh:1.2,ls:0,rot:0,bg:"",fit:true,th:140,x:100,y:60,...o});
const hasEmoji=t=>String(t).split("\n").some(l=>segs(l).some(s=>s.emoji));
let FONTS=[["Arial","Arial"],["Arial Black","Arial Black"],["Microsoft JhengHei","微軟正黑體"],["PMingLiU","新細明體"],["DFKai-SB","標楷體"],["Segoe UI","Segoe UI"],["Times New Roman","Times New Roman"],["Georgia","Georgia"],["Impact","Impact"],["Courier New","Courier New"],["Verdana","Verdana"]];
const famOf=f=>{if(!f)return FAM;const d=FONTS.find(x=>x[0]===f);return [f,d&&d[1]!==f?d[1]:""].filter(Boolean).map(n=>`"${n.replace(/["\\]/g,"")}"`).join(",")+","+FAM};
const PICS=new Map();
function picOf(e){
  let im=PICS.get(e.pid);
  if(!im){im=new Image();PICS.set(e.pid,im);im.onload=()=>{L.text.forEach(r=>{if(r.els?.some(x=>x.pid===e.pid))touch(r)});if(S.mode==="text")refresh()};im.src=e.src}
  return im.complete&&im.naturalWidth?im:null;
}
const picReady=e=>new Promise(ok=>{if(e.k!=="pic"||picOf(e))return ok();const im=PICS.get(e.pid);im.addEventListener("load",ok,{once:true});im.addEventListener("error",ok,{once:true})});
function ensure(r){if(!r.els){r.els=[newText({text:r.text||"",size:S.tx,b:S.pf==="bold"})];delete r.text}r.frame??="";r._s=Math.min(r._s||0,Math.max(0,r.els.length-1));return r}
const touch=r=>{r._v=(r._v||0)+1};
function turn(m,w,h,rot){
  for(let n=(rot||0)/90;n>0;n--){const o=new Uint8Array(w*h);for(let y=0;y<h;y++)for(let x=0;x<w;x++)o[x*h+(h-1-y)]=m[y*w+x];m=o;[w,h]=[h,w]}
  return {m,w,h};
}
function trim(b,w,h){
  let x0=w,x1=-1,y0=h,y1=-1;for(let y=0;y<h;y++)for(let x=0;x<w;x++)if(b[y*w+x]){if(x<x0)x0=x;if(x>x1)x1=x;if(y<y0)y0=y;if(y>y1)y1=y}
  if(x1<0)return null;const nw=x1-x0+1,nh=y1-y0+1,m=new Uint8Array(nw*nh);for(let y=0;y<nh;y++)for(let x=0;x<nw;x++)m[y*nw+x]=b[(y+y0)*w+x+x0];return {m,w:nw,h:nh};
}
const elCache=new Map();
function renderEl(e){
  if(e.k==="pic"&&!picOf(e))return null;
  const key=JSON.stringify(e.k==="pic"?[e.pid,e.w,e.rot,e.dm,e.th]:[e.text,e.font,e.size,e.b,e.i,e.al,e.lh,e.ls,e.rot,e.bg,e.fit,e.th]);
  if(!elCache.has(key)){if(elCache.size>300)elCache.clear();elCache.set(key,e.k==="pic"?renderPic(e):renderText(e))}
  return elCache.get(key);
}
function renderPic(e){
  const im=picOf(e),w=Math.max(4,Math.round(e.w)),h=Math.max(4,Math.round(w*im.naturalHeight/im.naturalWidth)),g=mk(w,h).getContext("2d");
  g.fillStyle="#fff";g.fillRect(0,0,w,h);g.imageSmoothingQuality="high";g.drawImage(im,0,0,w,h);
  return {...turn(grayBits(g,w,h,e.dm,e.th),w,h,e.rot),pad:0};
}
function renderText(e){
  if(!e.text.trim())return null;
  const k=4,g0=mk(8,8).getContext("2d"),lines=e.text.replace(/\s+$/,"").split("\n").map(segs),n=lines.length;
  const font=p=>`${e.i?"italic ":""}${e.b?700:400} ${p}px ${famOf(e.font)}`;
  let P=e.size*8*k;const set=(g,p)=>{g.font=font(p);g.letterSpacing=(e.ls*p).toFixed(2)+"px"};
  set(g0,P);
  const lw=(g,l)=>l.reduce((a,s)=>a+g.measureText(s.t).width,0), str=l=>l.map(s=>s.t).join("")||" ";
  const wmax=Math.max(...lines.map(l=>lw(g0,l)))-e.ls*P, a=g0.measureText(str(lines[0])).actualBoundingBoxAscent, d=g0.measureText(str(lines[n-1])).actualBoundingBoxDescent;
  const hh=(n-1)*e.lh*P+a+d, side=(e.rot||0)%180!==0;
  let pad=e.bg?Math.max(4,Math.round(e.size*8*.18)):0, f=1;
  if(e.fit){f=Math.min(1,((side?114:188)-2*pad)*k/wmax,((side?188:114)-2*pad)*k/hh);P*=f}
  const m=Math.ceil(P*.6), cw=Math.min(8000,Math.ceil(wmax*f+2*m)), ch=Math.min(5000,Math.ceil(hh*f+2*m)), c=mk(cw,ch), g=c.getContext("2d",{willReadFrequently:true});
  g.fillStyle="#fff";g.fillRect(0,0,cw,ch);g.fillStyle="#000";set(g,P);
  const emo=hasEmoji(e.text), eg=emo?mk(cw,ch).getContext("2d",{willReadFrequently:true}):null;if(emo){eg.fillStyle="#000";set(eg,P)}
  lines.forEach((l,i)=>{const w=lw(g,l)-e.ls*P;let x=m+(e.al==="left"?0:e.al==="right"?wmax*f-w:(wmax*f-w)/2);const y=m+a*f+i*e.lh*P;l.forEach(s=>{(s.emoji?eg:g).fillText(s.t,x,y);x+=g.measureText(s.t).width})});
  if(emo)drawEmoji(g,eg,cw,ch,k,e.th);
  const w=Math.ceil(cw/k),h=Math.ceil(ch/k),o=mk(w,h).getContext("2d");
  o.fillStyle="#fff";o.fillRect(0,0,w,h);o.imageSmoothingQuality="high";o.drawImage(c,0,0,cw/k,ch/k);
  const t=trim(grayBits(o,w,h,"thresh",128),w,h);if(!t)return null;
  return {...turn(t.m,t.w,t.h,e.rot),pad,real:P/8/k,cut:f<.995};
}
const anchor=e=>e.k==="pic"||(e.rot||0)%180?"center":e.al;
function boxOf(e){const R=renderEl(e);if(!R)return null;const a=anchor(e);return {R,x:Math.round(a==="left"?e.x:a==="right"?e.x-R.w:e.x-R.w/2),y:Math.round(e.y-R.h/2),w:R.w,h:R.h}}
function place(e,x,y){const R=renderEl(e);if(!R)return;const a=anchor(e);e.x=a==="left"?x:a==="right"?x+R.w:x+R.w/2;e.y=y+R.h/2}
function compose(r){
  ensure(r);const b=new Uint8Array(W*H);let clip=false;
  if(r.frame){const g=white();g.lineWidth=2;g.beginPath();r.frame==="round"?g.roundRect(4,4,W-8,H-8,12):g.rect(4,4,W-8,H-8);g.stroke();toBits(g).forEach((v,i)=>{if(v)b[i]=1})}
  for(const e of r.els){
    const B=boxOf(e);if(!B)continue;const p=B.R.pad;
    if(p){const bar=e.bg==="bar",v=(e.rot||0)%180!==0,x0=bar&&!v?0:B.x-p,x1=bar&&!v?W:B.x+B.w+p,y0=bar&&v?0:B.y-p,y1=bar&&v?H:B.y+B.h+p;
      for(let y=Math.max(0,y0);y<Math.min(H,y1);y++)for(let x=Math.max(0,x0);x<Math.min(W,x1);x++)b[y*W+x]=1}
    if(B.x<0||B.y<0||B.x+B.w>W||B.y+B.h>H)clip=true;
    for(let y=0;y<B.h;y++)for(let x=0;x<B.w;x++)if(B.R.m[y*B.w+x]){const X=x+B.x,Y=y+B.y;if(X>=0&&X<W&&Y>=0&&Y<H)b[Y*W+X]=p?0:1}
  }
  r._clip=clip;return b;
}

/* ---------- 編輯器 ---------- */
const design=()=>S.mode==="text"&&L.text.length?ensure(current()):null;
const elem=()=>{const r=design();return r&&r.els[r._s]};
const snapOf=r=>JSON.stringify({els:r.els,frame:r.frame},noU);
function hist(tag){const r=design(),t=Date.now();r._u??=[];if(!(tag&&tag===r._tag&&t-r._t<900)){r._u.push(snapOf(r));if(r._u.length>40)r._u.shift();r._r=[]}r._tag=tag;r._t=t}
function step(from,to){const r=design();if(!r?.[from]?.length)return;(r[to]??=[]).push(snapOf(r));Object.assign(r,JSON.parse(r[from].pop()));r._tag="";r._s=Math.min(r._s,Math.max(0,r.els.length-1));changed()}
function changed(){const r=design();if(r)touch(r);refresh()}
function edit(tag,fn,keep){ // keep：改完之後左上角或錨點不變
  const e=elem();if(!e)return;hist(tag);const B=keep==="box"?boxOf(e):null;fn(e);if(B){const N=boxOf(e);if(N)place(e,B.x+Math.round((B.w-N.w)/2),B.y+Math.round((B.h-N.h)/2))}changed();
}
const short=e=>{if(e.k==="pic")return "圖片";const t=[...e.text.trim().split("\n")[0]];return t.length>14?t.slice(0,13).join("")+"…":t.join("")||"（空白文字）"};
const nameOf=r=>(r.els||[]).filter(e=>e.k==="text"&&e.text.trim()).map(e=>e.text.trim().replace(/\s*\n\s*/g," ")).join(" ").slice(0,40)||(r.els?.some(e=>e.k==="pic")?"圖片設計":"空白標籤");
let guides=[];
function drawEditor(){
  const r=design();$("editor").hidden=!r;$("props").hidden=!r||!r.els.length;if(!r)return;
  const c=check(r);show($("ed"),finish(compose(r),S.mark,true));
  const e=elem(),B=e&&boxOf(e),p=B?.R.pad||0,bx=$("ebox");
  bx.hidden=!B;if(B){bx.style.left=(B.x-p)/W*100+"%";bx.style.top=(B.y-p)/H*100+"%";bx.style.width=(B.w+2*p)/W*100+"%";bx.style.height=(B.h+2*p)/H*100+"%"}
  $("guides").innerHTML=guides.map(([v,n])=>`<i class="${v?"gv":"gh"}" style="${v?"left":"top"}:${n/(v?W:H)*100}%"></i>`).join("");
  $("chips").innerHTML=r.els.map((x,i)=>`<button data-el="${i}" aria-pressed="${i===r._s}">${esc(short(x))}</button>`).join("");
  $("undo").disabled=!r._u?.length;$("redo").disabled=!r._r?.length;$("dupEl").disabled=$("delEl").disabled=!e;
  $("eHint").textContent=r._clip&&!c.empty?"有內容超出標籤，超出的部分不會印出。":"拖動方塊可移動，拖右下角可改大小。方向鍵每次移動 1 點，加 Shift 移動 1 mm。";$("eHint").className="hint"+(r._clip&&!c.empty?" badt":"");
  $("frame").value=r.frame;
  if(!e)return;
  document.querySelectorAll("[data-k2]").forEach(x=>x.hidden=!x.dataset.k2.split(" ").includes(e.k));
  $("propT").textContent=e.k==="pic"?"選取的圖片":"選取的文字";
  const put=(id,v)=>{const x=$(id);if(document.activeElement!==x||x.type==="range")x.value=v};
  if(e.k==="text"){
    put("eText",e.text);if(e.font&&![...$("eFont").options].some(o=>o.value===e.font))$("eFont").add(new Option(e.font+"（此電腦未安裝）",e.font));$("eFont").value=e.font;
    put("eSize",e.size);$("eSizeO").textContent=(+e.size).toFixed(2).replace(/0$/,"")+" mm";$("eReal").textContent=B?.R.cut?`內容較長，已自動縮至 ${B.R.real.toFixed(1)} mm`:"";
    $("eB").setAttribute("aria-pressed",!!e.b);$("eI").setAttribute("aria-pressed",!!e.i);
    document.querySelectorAll("#eAl button").forEach(x=>x.setAttribute("aria-pressed",x.dataset.v===e.al));
    $("eBg").value=e.bg;put("eLh",e.lh);$("eLhO").textContent=(+e.lh).toFixed(2);put("eLs",e.ls);$("eLsO").textContent=Math.round(e.ls*100)+"%";$("eFit").checked=e.fit;
  }else{put("eW",e.w);$("eWO").textContent=(e.w/8).toFixed(1)+" mm";$("eDm").value=e.dm}
  $("eThL").hidden=e.k==="text"&&!hasEmoji(e.text);$("eThN").textContent=e.k==="pic"?"圖片深淺":"Emoji 深淺";put("eTh",e.th);
  document.querySelectorAll("#eRot button").forEach(x=>x.setAttribute("aria-pressed",+x.dataset.v===(e.rot||0)));
  put("eX",B?+(B.x/8).toFixed(2):"");put("eY",B?+(B.y/8).toFixed(2):"");$("eX").disabled=$("eY").disabled=!B;
}
function fillFonts(){
  const common=["Microsoft JhengHei","PMingLiU","MingLiU","DFKai-SB","Arial","Arial Black","Segoe UI","Times New Roman","Georgia","Impact","Verdana","Comic Sans MS","Courier New","Bahnschrift"],has=FONTS.filter(f=>common.includes(f[0])).sort((a,b)=>common.indexOf(a[0])-common.indexOf(b[0]));
  const op=f=>`<option value="${esc(f[0])}" style="font-family:'${esc(f[0].replace(/'/g,""))}'">${esc(f[1])}</option>`;
  $("eFont").innerHTML=`<option value="">預設字型</option><optgroup label="常用">${has.map(op).join("")}</optgroup><optgroup label="所有已安裝字型">${FONTS.filter(f=>!has.includes(f)).map(op).join("")}</optgroup>`;
}
function addEl(e){hist("");const r=design();r.els.push(e);r._s=r.els.length-1;changed()}
function addTextEl(){const r=design();let y=60;const last=r.els.length&&boxOf(r.els[r.els.length-1]);if(last)y=last.y+last.h+16>104?20:last.y+last.h+16;addEl(newText({size:3,y,font:elem()?.font||"",text:"新文字"}));$("eText").focus();$("eText").select()}
function addPicEl(p){addEl({k:"pic",pid:p.pid||rid(),src:p.src,w:Math.round(Math.min(90,90*p.w/p.h)),rot:0,dm:p.dm||S.dm,th:p.th??S.th,x:100,y:60})}
function removeEl(){const r=design();if(!elem())return;hist("");r.els.splice(r._s,1);r._s=Math.max(0,r._s-1);changed()}
$("addText").onclick=addTextEl;$("addPic").onclick=()=>openLib("image",true);
$("dupEl").onclick=()=>{const e=copy(elem());e.x+=8;e.y+=8;addEl(e)};$("delEl").onclick=removeEl;
$("undo").onclick=()=>step("_u","_r");$("redo").onclick=()=>step("_r","_u");
$("dupLab").onclick=()=>{const r=design(),n={...copy(r),id:++uid,lib:undefined};L.text.splice(L.text.indexOf(r)+1,0,n);sel.text=n.id;renderList()};
$("chips").onclick=e=>{const i=e.target.dataset.el;if(i!=null){design()._s=+i;refresh();document.querySelector(`#chips [data-el="${i}"]`)?.focus()}};
$("eText").oninput=e=>edit("text",x=>x.text=e.target.value);
$("eFont").onchange=e=>edit("",x=>x.font=e.target.value);
$("eSize").oninput=e=>edit("size",x=>x.size=+e.target.value);
$("eW").oninput=e=>edit("w",x=>x.w=+e.target.value);
$("eB").onclick=()=>edit("",x=>x.b=!x.b);$("eI").onclick=()=>edit("",x=>x.i=!x.i);
$("eAl").onclick=e=>{const v=e.target.dataset.v;if(v)edit("",x=>x.al=v,"box")};
$("eBg").onchange=e=>edit("",x=>x.bg=e.target.value);
$("eLh").oninput=e=>edit("lh",x=>x.lh=+e.target.value);$("eLs").oninput=e=>edit("ls",x=>x.ls=+e.target.value);
$("eFit").onchange=e=>edit("",x=>x.fit=e.target.checked);
$("eDm").onchange=e=>edit("",x=>x.dm=e.target.value);$("eTh").oninput=e=>edit("th",x=>x.th=+e.target.value);
$("eRot").onclick=e=>{const v=e.target.dataset.v;if(v!=null)edit("",x=>x.rot=+v,"box")};
for(const [id,ax] of [["eX","x"],["eY","y"]])$(id).oninput=e=>{const v=parseFloat(e.target.value),B=elem()&&boxOf(elem());if(!Number.isFinite(v)||!B)return;edit(id,x=>place(x,ax==="x"?Math.round(v*8):B.x,ax==="y"?Math.round(v*8):B.y))};
$("ePos").onclick=e=>{const v=e.target.dataset.p;if(v==null)return;const B=boxOf(elem());if(!B)return;const m=6+B.R.pad,h=v%3,q=Math.floor(v/3),at=(i,len,max)=>i===0?m:i===1?Math.round((max-len)/2):max-len-m;edit("",x=>place(x,at(h,B.w,W),at(q,B.h,H)))};
$("frame").onchange=e=>{hist("");design().frame=e.target.value;changed()};
const paper=$("paper");let drag=null;
const spot=e=>{const b=$("ed").getBoundingClientRect();return [(e.clientX-b.left)/b.width*W,(e.clientY-b.top)/b.height*H]};
function hit(x,y){const r=design();const ok=(e,m)=>{const B=boxOf(e);if(!B)return false;const p=B.R.pad+m;return x>=B.x-p&&x<=B.x+B.w+p&&y>=B.y-p&&y<=B.y+B.h+p};if(r.els[r._s]&&ok(r.els[r._s],0))return r._s;for(const m of [0,4])for(let i=r.els.length-1;i>=0;i--)if(ok(r.els[i],m))return i;return -1}
paper.onpointerdown=e=>{
  const r=design();if(!r||e.button)return;const [x,y]=spot(e),size=e.target.id==="grip";
  if(!size){const i=hit(x,y);if(i<0)return;r._s=i}
  const el=elem(),B=boxOf(el);drag={x,y,B,el,size,start:el.k==="pic"?el.w:Math.min(el.size,B.R.real||el.size),moved:false};paper.setPointerCapture(e.pointerId);paper.focus({preventScroll:true});e.preventDefault();refresh();
};
paper.onpointermove=e=>{
  if(!drag)return;const [x,y]=spot(e),{B,el}=drag;let dx=x-drag.x,dy=y-drag.y;
  if(!drag.moved){if(Math.hypot(dx,dy)<1.5)return;hist("");drag.moved=true}
  if(drag.size){
    const q=Math.max(.08,Math.max((B.w+dx)/B.w,(B.h+dy)/B.h));
    if(el.k==="pic")el.w=Math.round(Math.min(200,Math.max(16,drag.start*q)));else el.size=Math.min(14,Math.max(1.5,Math.round(drag.start*q*8)/8));
    place(el,B.x,B.y);guides=[];
  }else{
    let nx=Math.round(B.x+dx),ny=Math.round(B.y+dy);guides=[];
    if(!e.altKey){
      const o=design().els.filter(z=>z!==el).map(boxOf).filter(Boolean),fit=(pos,len,lines)=>{let best=null;lines.forEach((l,i)=>{for(const f of i?[0,.5,1]:[.5]){const d=l-(pos+len*f),c=Math.abs(d)-(i?0:1.6);if(Math.abs(d)<=2.5&&(!best||c<best[2]))best=[d,l,c]}});return best};
      const sx=fit(nx,B.w,[W/2,...o.flatMap(b=>[b.x,b.x+b.w/2,b.x+b.w])]),sy=fit(ny,B.h,[H/2,...o.flatMap(b=>[b.y,b.y+b.h/2,b.y+b.h])]);
      if(sx){nx=Math.round(nx+sx[0]);guides.push([1,sx[1]])}if(sy){ny=Math.round(ny+sy[0]);guides.push([0,sy[1]])}
    }
    place(el,nx,ny);
  }
  changed();
};
paper.onpointerup=paper.onpointercancel=()=>{if(!drag)return;drag=null;guides=[];refresh()};
paper.ondblclick=()=>{if(elem()?.k==="text"){$("eText").focus();$("eText").select()}};
paper.onkeydown=e=>{
  const d={ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]}[e.key],el=elem();if(!el)return;
  if(d){const B=boxOf(el),n=e.shiftKey?8:1;if(!B)return;e.preventDefault();edit("nudge",x=>place(x,B.x+d[0]*n,B.y+d[1]*n))}
  else if(e.key==="Delete"||e.key==="Backspace"){e.preventDefault();removeEl()}
};
document.addEventListener("keydown",e=>{
  if(S.mode!=="text"||!(e.ctrlKey||e.metaKey)||document.querySelector("dialog[open]")||e.target.matches("textarea,input:not([type=range]):not([type=checkbox])"))return;
  const k=e.key.toLowerCase();if(k==="z"){e.preventDefault();e.shiftKey?step("_r","_u"):step("_u","_r")}else if(k==="y"){e.preventDefault();step("_r","_u")}
});

/* ---------- 圖庫：存在電腦硬碟，關閉瀏覽器或重開電腦都保留 ---------- */
let LIB=[],libKind="image",libInsert=false;
const ident=(kind,d)=>kind==="image"?d.src:d.els.map(e=>e.k==="pic"?e.pid:e.text).join("\u0001");
const dataOf=(kind,r)=>kind==="image"?{src:r.src,imgName:r.imgName,dm:r.dm,th:r.th}:copy({els:r.els,frame:r.frame});
const putLib=it=>api("/lib",{method:"POST",headers:{"X-Id":it.id},body:JSON.stringify(it)});
async function keep(kind,r){
  const d=dataOf(kind,r),full=JSON.stringify(d);
  let it=LIB.find(x=>x.id===r.lib&&x.kind===kind&&ident(kind,x.data)===ident(kind,d))||LIB.find(x=>x.kind===kind&&(kind==="image"?x.data.src===d.src:JSON.stringify(x.data)===full));
  const fresh=!it;if(fresh)it={id:rid(),kind,name:kind==="image"?(r.imgName||"圖片").replace(/\.[a-z0-9]{2,5}$/i,""):nameOf(r)};
  const next={...it,data:d,used:Date.now()};await putLib(next);
  if(fresh)LIB.push(next);else LIB[LIB.indexOf(it)]=next;r.lib=next.id;return fresh;
}
function openLib(kind,insert=false){libKind=kind;libInsert=insert;$("libQ").value="";$("libT").textContent=insert?"加入圖片到設計":"圖庫";$("libPick").hidden=!insert;$("libTabs").hidden=insert;drawLib();if(!$("lib").open)$("lib").showModal()}
async function thumb(cv,it){
  if(it.kind==="image"){const im=new Image();im.onload=()=>show(cv,picBits(im,it.data.dm,it.data.th));im.src=it.data.src}
  else{const r=copy(it.data);await Promise.all(r.els.map(picReady));show(cv,compose(r))}
}
function drawLib(){
  const q=$("libQ").value.trim().toLowerCase(),all=LIB.filter(x=>x.kind===libKind),l=all.filter(x=>x.name.toLowerCase().includes(q)).sort((a,b)=>b.used-a.used);
  document.querySelectorAll("#libTabs button").forEach(b=>{b.setAttribute("aria-pressed",b.dataset.kind===libKind);b.textContent=`${b.dataset.kind==="image"?"圖片":"文字設計"}（${LIB.filter(x=>x.kind===b.dataset.kind).length}）`});
  $("libGrid").innerHTML=l.map(x=>`<div class="card" data-id="${x.id}"><button class="use" aria-label="使用 ${esc(x.name)}"><canvas width="200" height="120"></canvas></button><input value="${esc(x.name)}" aria-label="名稱"><div><small>${new Date(x.used).toLocaleDateString("zh-HK",{year:"numeric",month:"numeric",day:"numeric"})}</small><button class="rm">刪除</button></div></div>`).join("");
  $("libNone").hidden=l.length>0;$("libNone").textContent=all.length?"找不到符合的項目。":libKind==="image"?"未有圖片。印過的圖片會自動存到這裡。":"未有文字設計。印過的設計會自動存到這裡。";
  $("libGrid").querySelectorAll(".card").forEach(c=>thumb(c.querySelector("canvas"),LIB.find(x=>x.id===c.dataset.id)));
}
function useLib(it){
  $("lib").close();
  if(it.kind==="image"){
    if(libInsert){const im=new Image();im.onload=()=>addPicEl({pid:it.id,src:it.data.src,w:im.width,h:im.height,dm:it.data.dm,th:it.data.th});im.src=it.data.src;return}
    const r={id:++uid,...it.data,lib:it.id,qty:1};L.image.push(r);sel.image=r.id;loadPic(r);setMode("image");
  }else{
    const r=ensure({id:++uid,...copy(it.data),lib:it.id,qty:1});if(L.text.length===1&&check(L.text[0],"text").empty)L.text.length=0;L.text.push(r);sel.text=r.id;setMode("text");
  }
}
$("openLib").onclick=()=>openLib(S.mode==="text"?"text":"image");$("libClose").onclick=()=>$("lib").close();$("libQ").oninput=drawLib;
$("libTabs").onclick=e=>{const k=e.target.dataset.kind;if(k){libKind=k;drawLib()}};
$("libPick").onclick=()=>$("elFile").click();
$("elFile").onchange=async e=>{const f=e.target.files[0];e.target.value="";if(!f)return;try{const p=await readPic(f);$("lib").close();addPicEl(p)}catch(x){alert(`無法讀取圖片：${f.name}`)}};
$("libGrid").onclick=async e=>{
  const c=e.target.closest(".card");if(!c)return;const it=LIB.find(x=>x.id===c.dataset.id);
  if(e.target.closest(".use"))useLib(it);
  else if(e.target.matches(".rm")&&confirm(`從圖庫永久刪除「${it.name}」？`)){try{await api("/lib",{method:"DELETE",headers:{"X-Id":it.id}});LIB=LIB.filter(x=>x!==it);drawLib()}catch(x){alert("未能刪除："+x.message)}}
};
$("libGrid").onchange=async e=>{const c=e.target.closest(".card"),it=LIB.find(x=>x.id===c.dataset.id),n=e.target.value.trim();if(!n){e.target.value=it.name;return}const old=it.name;it.name=n;try{await putLib(it)}catch(x){it.name=old;e.target.value=old;alert("未能改名："+x.message)}};

/* ---------- 清單 ---------- */
function fields(r){
  if(S.mode==="text"||S.mode==="image")return `<div class="fields"><div class="pic"><span class="nm"></span></div></div>`;
  const price=`<label><span>價格 HK$</span><input data-k="price" type="number" min="0" step="any" value="${esc(r.price)}"></label>`;
  if(S.mode==="price")return `<div class="fields">${price}</div>`;
  const c=isCustom(r),o=(v,t,on)=>`<option value="${v}"${on?" selected":""}>${t}</option>`;
  return `<div class="fields f-full"><label><span>商品</span><select data-type>${o("Cloth","Cloth",!c&&r.name==="Cloth")}${o("Zakka","Zakka",!c&&r.name==="Zakka")}${o("custom","自訂",c)}</select>${c?`<input class="name2" data-k="name" aria-label="商品名稱" placeholder="商品名稱" value="${esc(r.name)}">`:""}</label>${price}<label><span>編號（留空自動產生）</span><input data-k="code" value="${esc(r.code)}" placeholder="${esc(autoCode({...r,code:""}))}"></label></div>`;
}
function renderList(){
  $("list").innerHTML=rows().map((r,i)=>`<div class="item${listKey()==="goods"?"":" wide"}" data-id="${r.id}"><button class="thumb" aria-label="預覽第 ${i+1} 行"><canvas width="200" height="120"></canvas></button>${fields(r)}<label class="q"><span>數量</span><input data-k="qty" type="number" min="0" max="999" step="1" value="${esc(r.qty)}"></label><button class="one" title="只列印這一款">列印</button>${listKey()==="goods"?"":`<button class="keep" title="不列印，只存到圖庫">存圖庫</button>`}<button class="del" aria-label="刪除第 ${i+1} 行">✕</button><p class="err" hidden></p></div>`).join("");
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
    const nm=el.querySelector(".nm");if(nm)nm.textContent=S.mode==="text"?nameOf(r):r.imgName||"圖片";
    const kp=el.querySelector(".keep");if(kp)kp.disabled=!!c.empty;
    el.querySelector(".one").disabled=!!(c.err||c.empty||!q);
    if(c.err)bad=true;else if(!c.empty&&q){n+=q;kinds++}
  });
  const b=cur&&bits(cur);show($("big"),b);show($("small"),b);
  if(S.mode==="image"){$("iDm").disabled=$("iTh").disabled=$("toDesign").disabled=!cur?._im;$("iDm").value=cur?.dm||S.dm;$("iTh").value=cur?.th??S.th}
  drawEditor();
  const c=cur?check(cur):{empty:S.mode==="image"?"未加入圖片":"清單沒有標籤"};
  let cap=c.err||c.empty||"實際大小（25 × 15 mm）";
  if(!c.err&&!c.empty&&S.mode==="full"){const i=barInfo(autoCode(cur));cap+=`，條碼闊 ${(i.dots/8).toFixed(1)} mm`;if(i.cut)cap+="。編號較長，已自動改用細條碼"}
  $("cap").textContent=cap;
  $("go").textContent=n?`列印全部（${kinds} 款，共 ${n} 張）`:"列印全部";$("go").disabled=!n||bad||!$("printer").value;
  save();
}
function setMode(m){
  S.mode=m;document.body.dataset.mode=m;document.querySelectorAll("#tabs button").forEach(b=>{const on=b.dataset.mode===m;b.setAttribute("aria-selected",on);b.tabIndex=on?0:-1});
  document.querySelectorAll("[data-for]").forEach(e=>e.hidden=!e.dataset.for.split(" ").includes(m));
  $("drop").hidden=$("add").hidden=false;$("drop").hidden=m!=="image";$("add").hidden=m==="image";$("openImport").hidden=m==="text"||m==="image";$("openLib").hidden=m!=="text"&&m!=="image";$("add").textContent=m==="text"?"＋ 新增標籤":"＋ 新增一行";
  say("");renderList();
}
function addRow(){
  say("");
  const l=rows(),last=l[l.length-1];
  const r=S.mode==="text"?ensure({els:[newText({font:elem()?.font||""})],qty:1}):{name:last?.name??"Cloth",custom:last?.custom,price:"",code:"",qty:1};
  r.id=++uid;l.push(r);sel[listKey()]=r.id;renderList();
  if(S.mode==="text")$("eText").focus();else document.querySelector(`.item[data-id="${r.id}"] [data-k="price"]`).focus();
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
$("iDm").onchange=e=>{const r=current();if(r){r.dm=S.dm=e.target.value;refresh()}};
$("iTh").oninput=e=>{const r=current();if(r){r.th=S.th=+e.target.value;refresh()}};
$("toDesign").onclick=()=>{const r=current(),i=r._im,n=ensure({id:++uid,qty:r.qty,els:[]});if(L.text.length===1&&check(L.text[0],"text").empty)L.text.length=0;L.text.push(n);sel.text=n.id;setMode("text");addPicEl({src:r.src,w:i.width,h:i.height,dm:r.dm,th:r.th})};
$("list").addEventListener("click",e=>{
  const el=e.target.closest(".item");if(!el)return;const l=rows(),r=find(el.dataset.id);
  if(e.target.matches(".del")){l.splice(l.indexOf(r),1);if(!l.length&&S.mode!=="image")addRow();else renderList()}
  else if(e.target.matches(".one"))print([r]);
  else if(e.target.matches(".keep")){const k=S.mode;e.target.disabled=true;keep(k,r).then(f=>say(f?"已存入圖庫。":"圖庫內的版本已更新。")).catch(x=>say("未能存入圖庫："+x.message,true)).finally(()=>{e.target.disabled=false})}
  else if(e.target.closest(".thumb,.pic")){sel[listKey()]=r.id;refresh()}
});

/* ---------- 圖片 ---------- */
function loadPic(r){const im=new Image();im.onload=()=>{r._im=im;if(S.mode==="image")refresh()};im.src=r.src}
function readPic(file){return new Promise((ok,no)=>{
  const url=URL.createObjectURL(file),im=new Image();
  im.onload=()=>{ // 縮成標籤兩倍大小，方便儲存
    const s=Math.min(1,W*2/im.width,H*2/im.height),c=mk(Math.max(1,Math.round(im.width*s)),Math.max(1,Math.round(im.height*s))),g=c.getContext("2d");
    g.fillStyle="#fff";g.fillRect(0,0,c.width,c.height);g.imageSmoothingQuality="high";g.drawImage(im,0,0,c.width,c.height);URL.revokeObjectURL(url);
    ok({src:c.toDataURL("image/png"),name:file.name||"貼上的圖片",w:c.width,h:c.height});
  };
  im.onerror=()=>{URL.revokeObjectURL(url);no(new Error("unreadable"))};im.src=url;
})}
async function addPics(files){
  const f=[...files].filter(x=>x.type.startsWith("image/"));if(!f.length)return;
  const inDesign=S.mode==="text"&&design();if(!inDesign&&S.mode!=="image")setMode("image");
  for(const file of f){
    try{const p=await readPic(file);if(inDesign)addPicEl(p);else{const r={id:++uid,src:p.src,imgName:p.name,dm:S.dm,th:S.th,qty:1};L.image.push(r);sel.image=r.id;loadPic(r);renderList()}}
    catch(e){say(`無法讀取圖片：${file.name}`,true)}
  }
}
$("pick").onclick=()=>$("files").click();
$("files").onchange=e=>{addPics(e.target.files);e.target.value=""};
document.addEventListener("dragover",e=>{e.preventDefault();$("drop").classList.add("over")});
document.addEventListener("dragleave",e=>{if(!e.relatedTarget)$("drop").classList.remove("over")});
document.addEventListener("drop",e=>{e.preventDefault();$("drop").classList.remove("over");addPics(e.dataTransfer.files)});
document.addEventListener("paste",e=>{if(e.clipboardData.files.length&&!document.querySelector("dialog[open]")){e.preventDefault();addPics(e.clipboardData.files)}});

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
const SEL=["size","pf"],CHK=["mark","flip"],NUM=["ps","bh","pp","density","ox","oy","gap","lead"];
function fillSet(){
  SEL.forEach(k=>$(k).value=S[k]);CHK.forEach(k=>$(k).checked=S[k]);NUM.forEach(k=>$(k).value=S[k]);
  document.querySelectorAll(".slide").forEach(l=>{const i=l.querySelector("input");if(!NUM.includes(i.id))return;l.querySelector("output").textContent=i.id==="density"?i.value:(+i.value).toFixed(1)+" mm"});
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
    const t=await r.text();if(!r.ok)throw new Error(t);say(`已送出 ${n} 張到打印機。`);busy=false;return true;
  }catch(e){if(e instanceof TypeError){offline(true);say("未能送出，列印程式沒有回應。",true)}else say("打印機沒有接收："+e.message,true)}
  busy=false;
}
async function print(list){
  const kind=S.mode,go=list.filter(r=>bits(r)&&qtyOf(r));
  if(!await send(go.map(r=>({b:bits(r),n:qtyOf(r)})))||(kind!=="text"&&kind!=="image"))return;
  try{for(const r of go)await keep(kind,r);say($("msg").textContent+"已存入圖庫。");save()}catch(e){say($("msg").textContent+"但未能存入圖庫："+e.message,true)}
}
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
load().then(()=>{fillSet();fillFonts();setMode(["full","price","text","image"].includes(S.mode)?S.mode:"full");if(S.printer&&[...$("printer").options].some(o=>o.value===S.printer))$("printer").value=S.printer});
</script>
</body>
</html>
'@
$token = [guid]::NewGuid().ToString('N')
$html = $html.Replace('__TOKEN__', $token)

$version = 'tsc-label-v4'
$dataDir = Join-Path $env:APPDATA 'TSCLabel'
$libDir = Join-Path $dataDir 'library'
[void][IO.Directory]::CreateDirectory($libDir)
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Save-Text([string]$file, [string]$text) {
  [IO.File]::WriteAllText("$file.tmp", $text, $utf8)
  [IO.File]::Copy("$file.tmp", $file, $true)
  [IO.File]::Delete("$file.tmp")
}
function Read-Body($req) {
  $sr = New-Object System.IO.StreamReader($req.InputStream, $utf8)
  $sr.ReadToEnd()
}
function Get-FontPairs {
  Add-Type -AssemblyName System.Drawing
  $fonts = New-Object System.Drawing.Text.InstalledFontCollection
  @($fonts.Families | ForEach-Object { [string]($_.GetName(1033) + "`t" + $_.Name) })
}
function Start-Web([int]$p) {
  $l = New-Object System.Net.HttpListener
  $l.Prefixes.Add("http://localhost:$p/")
  try { $l.Start(); return $l } catch { $l.Close(); return $null }
}
function Get-Running([int]$p) {
  try {
    $wc = New-Object System.Net.WebClient
    $wc.Proxy = $null
    return [string]$wc.DownloadString("http://localhost:$p/whoami")
  } catch { return '' }
}

$listener = $null
foreach ($port in 8731..8740) {
  $listener = Start-Web $port
  if ($listener) { break }
  $who = Get-Running $port
  if ($who -eq $version) { Start-Process "http://localhost:$port/"; exit 0 }
  if ($who -like 'tsc-label-*') {
    Write-Host ''
    Write-Host '  舊版標籤工具仍在運行。請關閉舊的黑色視窗，新版會自動開啟。'
    Write-Host '  An older version is still running. Close its window to continue.'
    while (-not $listener) { Start-Sleep -Seconds 1; $listener = Start-Web $port }
    break
  }
}
if (-not $listener) { throw 'Ports 8731-8740 are all in use.' }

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
    if ($path -eq '/whoami') { Send-Reply $res 200 'text/plain' $version; continue }
    if ($path -eq '/favicon.ico') { Send-Reply $res 404 'text/plain' ''; continue }
    if ($req.Headers['X-Token'] -ne $token) { Send-Reply $res 403 'text/plain' '請重新整理頁面。'; continue }
    if ($path -eq '/ping') { Send-Reply $res 200 'text/plain' 'ok'; continue }
    if ($path -eq '/state') {
      $file = Join-Path $dataDir 'state.json'
      if ($req.HttpMethod -eq 'POST') { Save-Text $file (Read-Body $req); Send-Reply $res 200 'text/plain' 'ok'; continue }
      $text = 'null'
      if (Test-Path -LiteralPath $file) { $text = [IO.File]::ReadAllText($file, $utf8) }
      Send-Reply $res 200 'application/json' $text
      continue
    }
    if ($path -eq '/lib') {
      if ($req.HttpMethod -eq 'GET') {
        $items = @(Get-ChildItem -LiteralPath $libDir -Filter '*.json' | ForEach-Object { [IO.File]::ReadAllText($_.FullName, $utf8).Trim() } | Where-Object { $_.StartsWith('{') -and $_.EndsWith('}') })
        Send-Reply $res 200 'application/json' ('[' + ($items -join ',') + ']')
        continue
      }
      $id = [string]$req.Headers['X-Id']
      if ($id -cnotmatch '^[a-z0-9]{6,24}$') { Send-Reply $res 400 'text/plain' 'bad id'; continue }
      $file = Join-Path $libDir "$id.json"
      if ($req.HttpMethod -eq 'POST') { Save-Text $file (Read-Body $req) } elseif ($req.HttpMethod -eq 'DELETE') { [IO.File]::Delete($file) }
      Send-Reply $res 200 'text/plain' 'ok'
      continue
    }
    if ($path -eq '/fonts') {
      Send-Reply $res 200 'application/json' (ConvertTo-Json -InputObject @(Get-FontPairs) -Compress)
      continue
    }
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
