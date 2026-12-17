let db, orderId=null, currentOrder=null, reader=null, controls=null, lastCode="",lastAt=0;
const $=id=>document.getElementById(id), esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
function openDB(){return new Promise((ok,no)=>{let r=indexedDB.open("arrival-ios-db",1);r.onupgradeneeded=()=>{let d=r.result;if(!d.objectStoreNames.contains("orders"))d.createObjectStore("orders",{keyPath:"id"});if(!d.objectStoreNames.contains("items")){let s=d.createObjectStore("items",{keyPath:"id"});s.createIndex("orderId","orderId");}};r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error);});}
function all(name){return new Promise((ok,no)=>{let r=db.transaction(name).objectStore(name).getAll();r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error);});}
function putMany(name,arr){return new Promise((ok,no)=>{let tx=db.transaction(name,"readwrite"),s=tx.objectStore(name);arr.forEach(x=>s.put(x));tx.oncomplete=ok;tx.onerror=()=>no(tx.error);});}
function byOrder(id){return new Promise((ok,no)=>{let r=db.transaction("items").objectStore("items").index("orderId").getAll(IDBKeyRange.only(id));r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error);});}
const aliases={CODICE:["CODICE","条码","商品条码","BARCODE","EAN","EAN CODE","CODE","COD"],ARTICOLO:["ARTICOLO","商品名称","商品名","名称","DESCRIZIONE","DESCRIPTION","ITEM"],QUANTITA:["QUANTITA","QUANTITÀ","数量","QTY","QUANTITY"],PREZZO:["PREZZO","价格","单价","PRICE"]};
function barcode(c){if(!c||c.v==null)return"";let v=String(c.v).trim();if(typeof c.v==="number"&&c.z&&/^0+$/.test(c.z))v=v.padStart(c.z.length,"0");return v;}
function parseExcel(file){return new Promise((ok,no)=>{let fr=new FileReader();fr.onerror=()=>no(Error("无法读取文件"));fr.onload=e=>{try{let wb=XLSX.read(e.target.result,{type:"array",cellNF:true}),ws=wb.Sheets[wb.SheetNames[0]],range=XLSX.utils.decode_range(ws["!ref"]||"A1"),pos={},head=-1;for(let r=range.s.r;r<=Math.min(range.e.r,29);r++){let f={};for(let c=range.s.c;c<=range.e.c;c++){let h=String(ws[XLSX.utils.encode_cell({r,c})]?.v??"").trim().toUpperCase();for(let [k,a] of Object.entries(aliases))if(a.includes(h))f[k]=c;}if(Object.keys(f).length===4){head=r;pos=f;break;}}if(head<0)throw Error("未找到四列表头：CODICE、ARTICOLO、QUANTITA、PREZZO");let rows=[],skip=0;for(let r=head+1;r<=range.e.r;r++){let cell=k=>ws[XLSX.utils.encode_cell({r,c:pos[k]})],code=barcode(cell("CODICE"));if(!code){skip++;continue;}let val=k=>{let c=cell(k);return c?.w??(c?.v==null?"":String(c.v));};rows.push({barcode:code,article:val("ARTICOLO"),quantity:val("QUANTITA"),price:val("PREZZO")});}if(!rows.length)throw Error("没有找到有效商品条码");ok({rows,skip});}catch(x){no(x);}};fr.readAsArrayBuffer(file);});}
function view(which){$("home").hidden=which!=="home";$("detail").hidden=which!=="detail";}
async function renderOrders(){let orders=(await all("orders")).sort((a,b)=>b.created-b.created);$("orders").innerHTML="";$("empty").hidden=orders.length>0;for(let o of orders){let its=await byOrder(o.id),n=its.filter(x=>x.arrived).length,b=document.createElement("button");b.className="order";b.innerHTML=`<span><b>${esc(o.name)}</b><span class="muted">${esc(o.createdText)} · ${its.length} 行商品</span></span><span class="green">${n}/${its.length} 已到货　›</span>`;b.onclick=()=>openOrder(o.id);$("orders").append(b);}}
async function openOrder(id){orderId=id;currentOrder=(await all("orders")).find(x=>x.id===id);$("orderName").textContent=currentOrder.name;$("search").value="";view("detail");await renderItems();}
async function renderItems(){let a=await byOrder(orderId),n=a.filter(x=>x.arrived).length;$("total").textContent=a.length;$("arrived").textContent=n;$("pending").textContent=a.length-n;$("progress").style.width=(a.length?n/a.length*100:0)+"%";let q=$("search").value.toLowerCase();$("items").innerHTML=a.filter(x=>!q||x.barcode.toLowerCase().includes(q)||x.article.toLowerCase().includes(q)).map(x=>`<div class="item"><div><b>${esc(x.article||"（无商品名称）")}</b><small>${esc(x.barcode)}<br>数量：${esc(x.quantity)}　价格：${esc(x.price)}</small></div><span class="pill ${x.arrived?"yes":""}">${x.arrived?"已到货":"未到货"}</span></div>`).join("");}
async function scanCode(code){let a=await byOrder(orderId),m=a.filter(x=>x.barcode===code);if(!m.length)return{type:"error",msg:"未找到条码："+code};let p=m.filter(x=>!x.arrived);if(!p.length)return{type:"warn",msg:"已经到货："+(m[0].article||code)};p.forEach(x=>{x.arrived=true;x.scannedAt=Date.now();});await putMany("items",p);await renderItems();return{type:"success",msg:"已到货："+(p[0].article||code)};}
let cameraSession=0, cameraStream=null;
async function startCamera(){
  if(!window.ZXingBrowser){alert("扫码组件没有加载成功。请检查网络后刷新网页；如果仍然失败，请联系我更新版本。");return;}
  if(!navigator.mediaDevices?.getUserMedia){alert("当前浏览器不支持摄像头，或网页不是 HTTPS。请用 Safari/Chrome 打开 HTTPS 地址。");return;}
  const session=++cameraSession;
  $("camera").hidden=false;
  $("cammsg").textContent="正在请求摄像头权限…";
  $("cammsg").style.color="";
  lastCode="";lastAt=0;
  try{
    const stream=await navigator.mediaDevices.getUserMedia({audio:false,video:{facingMode:{ideal:"environment"},width:{ideal:1280},height:{ideal:720}}});
    if(session!==cameraSession){stream.getTracks().forEach(t=>t.stop());return;}
    cameraStream=stream;
    const video=$("video");
    video.srcObject=stream;
    await video.play();
    if(session!==cameraSession){stream.getTracks().forEach(t=>t.stop());return;}
    reader=new ZXingBrowser.BrowserMultiFormatReader();
    controls=await reader.decodeFromStream(stream,video,async(result)=>{
      if(session!==cameraSession||!result)return;
      const code=result.getText().trim(),now=Date.now();
      if(!code)return;
      if(code===lastCode&&now-lastAt<2200)return;
      lastCode=code;lastAt=now;
      try{
        const r=await scanCode(code);
        if(session!==cameraSession)return;
        $("cammsg").textContent=r.msg;
        $("cammsg").style.color=r.type==="success"?"#83f0a8":r.type==="error"?"#ff9992":"#ffd27c";
        if(navigator.vibrate)navigator.vibrate(r.type==="success"?60:25);
        $("result").textContent=r.msg;$("result").className="result "+r.type;
      }catch(err){if(session===cameraSession)$("cammsg").textContent="处理扫码结果失败："+err.message;}
    });
    if(session===cameraSession)$("cammsg").textContent="摄像头已启动，请对准商品条码";
  }catch(e){
    if(session!==cameraSession)return;
    $("cammsg").textContent="摄像头启动失败："+(e.name||"")+" "+(e.message||e);
    $("cammsg").style.color="#ff9992";
    cameraStream?.getTracks().forEach(t=>t.stop());cameraStream=null;
  }
}
function stopCamera(){
  cameraSession++;
  try{controls?.stop();}catch(e){}
  controls=null;reader=null;
  if(cameraStream){cameraStream.getTracks().forEach(t=>t.stop());cameraStream=null;}
  const v=$("video");
  try{v.pause();}catch(e){}
  if(v.srcObject){v.srcObject.getTracks().forEach(t=>t.stop());v.srcObject=null;}
  $("camera").hidden=true;
}
$("file").onchange=async e=>{let f=e.target.files[0];if(!f)return;try{let {rows,skip}=await parseExcel(f),name=prompt("进货单名称：",f.name.replace(/\.(xlsx|xlsm)$/i,""));if(name===null)return;let id=crypto.randomUUID(),created=Date.now(),order={id,name:name.trim()||f.name,created,createdText:new Date(created).toLocaleString()};await putMany("orders",[order]);await putMany("items",rows.map((r,i)=>({id:id+"_"+i,orderId:id,...r,arrived:false})));await renderOrders();await openOrder(id);alert(`导入完成：${rows.length} 行商品，跳过 ${skip} 行空条码/备注`);}catch(x){alert("导入失败："+x.message);}e.target.value="";};
$("back").onclick=()=>{view("home");renderOrders();};$("del").onclick=async()=>{if(!confirm("确定删除这个进货单及全部记录？此操作不可恢复。"))return;let tx=db.transaction(["orders","items"],"readwrite");tx.objectStore("orders").delete(orderId);let req=tx.objectStore("items").index("orderId").openCursor(IDBKeyRange.only(orderId));req.onsuccess=()=>{let c=req.result;if(c){c.delete();c.continue();}};tx.oncomplete=()=>{orderId=null;currentOrder=null;view("home");renderOrders();};};
$("scan").addEventListener("click",startCamera);$("close").addEventListener("click",e=>{e.preventDefault();e.stopPropagation();stopCamera();});document.addEventListener("keydown",e=>{if(e.key==="Escape"&&!$("camera").hidden)stopCamera();});$("search").oninput=renderItems;$("help").onclick=()=>$("dlg").showModal();$("ok").onclick=()=>$("dlg").close();
(async()=>{try{db=await openDB();await renderOrders();if("serviceWorker"in navigator&&location.protocol.startsWith("http"))navigator.serviceWorker.register("./sw.js").catch(()=>{});}catch(e){alert("本地存储初始化失败："+e.message);}})();