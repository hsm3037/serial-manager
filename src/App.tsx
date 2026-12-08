import { useEffect, useMemo, useRef, useState } from "react";
import ExcelJS from "exceljs";
import { createWorker } from "tesseract.js";
import { Camera, FileSpreadsheet, ScanText, Download, Search, Trash2, RefreshCw, Save, Database } from "lucide-react";

type LogRow = { excelRow:number; no:string; name:string; car:string; maker:string; examples:string[]; targets:string[] };
type PhotoRecord = { id:string; excelRow:number; col:number; no:string; name:string; car:string; original:string; crop:string; text:string; createdAt:string; updatedAt:string };
const TARGET_COLS = [17,18,19,20,21,22];
const TARGET_LABELS = ["TS8 · U/F 54 · DM1","TS8 · U/F 53 · T","TS8 · U/F 52 · M2","TS8 · U/F 57 · M2","TS8 · U/F 56 · T","TS8 · U/F 55 · DM1"];
const DB_NAME = "serial-manager-db";
const STORE = "records";
const keyOf = (r:number,c:number) => `${r}:${c}`;

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve,reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE, { keyPath:"id" });
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function getAllRecords(): Promise<PhotoRecord[]> {
  const db = await openDB();
  return new Promise((resolve,reject) => {
    const req = db.transaction(STORE,"readonly").objectStore(STORE).getAll();
    req.onsuccess = () => { db.close(); resolve(req.result as PhotoRecord[]); };
    req.onerror = () => { db.close(); reject(req.error); };
  });
}
async function putRecord(record:PhotoRecord) {
  const db = await openDB();
  return new Promise<void>((resolve,reject) => {
    const tx = db.transaction(STORE,"readwrite");
    tx.objectStore(STORE).put(record);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
async function deleteRecord(id:string) {
  const db = await openDB();
  return new Promise<void>((resolve,reject) => {
    const tx = db.transaction(STORE,"readwrite");
    tx.objectStore(STORE).delete(id);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
function dataUrlBlob(dataUrl:string) {
  const [head,body] = dataUrl.split(",");
  const mime = head.match(/:(.*?);/)?.[1] || "image/jpeg";
  const binary = atob(body);
  const bytes = new Uint8Array(binary.length);
  for (let i=0;i<binary.length;i++) bytes[i] = binary.charCodeAt(i);
  return new Blob([bytes], {type:mime});
}

export default function App() {
  const [rows,setRows] = useState<LogRow[]>([]);
  const [photos,setPhotos] = useState<Record<string,PhotoRecord>>({});
  const [fileName,setFileName] = useState("엑셀 로그북을 불러오세요");
  const [tab,setTab] = useState<"source"|"ocr">("source");
  const [query,setQuery] = useState("");
  const [filter,setFilter] = useState("all");
  const [busy,setBusy] = useState(false);
  const [message,setMessage] = useState("");
  const [active,setActive] = useState<{row:LogRow;col:number}|null>(null);
  const [image,setImage] = useState<HTMLImageElement|null>(null);
  const [rect,setRect] = useState<{x:number;y:number;w:number;h:number}|null>(null);
  const [drag,setDrag] = useState<{x:number;y:number}|null>(null);
  const [crop,setCrop] = useState<string|null>(null);
  const [showCrop,setShowCrop] = useState(false);
  const [ocrRunning,setOcrRunning] = useState(false);
  const [sourceWorkbook,setSourceWorkbook] = useState<ArrayBuffer|null>(null);
  const [canvasSize,setCanvasSize] = useState({w:1,h:1});
  const inputRef = useRef<HTMLInputElement>(null);
  const cameraRef = useRef<HTMLInputElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    getAllRecords().then(list => setPhotos(Object.fromEntries(list.map(p=>[p.id,p]))))
      .catch(() => setMessage("스마트폰 저장공간을 읽지 못했습니다. 브라우저 저장 권한을 확인하세요."));
  }, []);

  const photoList = useMemo(()=>Object.values(photos).sort((a,b)=>a.excelRow-b.excelRow||a.col-b.col),[photos]);
  const saved = photoList.length;
  const converted = photoList.filter(p=>p.text.trim()).length;
  const duplicateCount = useMemo(()=>{
    const counts = new Map<string,number>();
    photoList.forEach(p=>{const v=p.text.trim().toUpperCase();if(v)counts.set(v,(counts.get(v)||0)+1);});
    return [...counts.values()].filter(n=>n>1).reduce((a,n)=>a+n,0);
  },[photoList]);
  const total = rows.reduce((n,r)=>n+r.targets.filter(v=>v.toUpperCase()!=="NA").length,0);

  async function importWorkbook(file:File) {
    setBusy(true); setMessage("");
    try {
      const buffer = await file.arrayBuffer();
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      const ws = wb.getWorksheet("Rev.B");
      if (!ws) throw new Error("엑셀에서 Rev.B 시트를 찾을 수 없습니다.");
      const parsed:LogRow[] = [];
      ws.eachRow((row,n)=>{
        if(n<8)return;
        const name = String(row.getCell(8).text??"").trim();
        if(!name)return;
        parsed.push({
          excelRow:n,
          no:String(row.getCell(2).text??""),
          name,
          car:String(row.getCell(9).text??""),
          maker:String(row.getCell(10).text??""),
          examples:[11,12,13,14,15,16].map(c=>String(row.getCell(c).text??"")),
          targets:TARGET_COLS.map(c=>String(row.getCell(c).text??"").trim())
        });
      });
      setRows(parsed); setSourceWorkbook(buffer); setFileName(file.name);
      setMessage(`Rev.B 불러오기 완료 · ${parsed.length}개 장치 행 · Q~V만 입력 대상으로 표시합니다.`);
    } catch(e) { setMessage(e instanceof Error?e.message:"엑셀 파일을 읽지 못했습니다."); }
    finally { setBusy(false); }
  }

  function startCapture(row:LogRow,col:number) {
    setActive({row,col}); setRect(null); setCrop(null); setImage(null);
    if(cameraRef.current){cameraRef.current.value="";cameraRef.current.click();}
  }
  function loadPhoto(file?:File) {
    if(!file||!active)return;
    const reader = new FileReader();
    reader.onload = () => {
      const im = new Image();
      im.onload = () => {
        const maxW=1200, scale=Math.min(1,maxW/im.width);
        const w=Math.round(im.width*scale), h=Math.round(im.height*scale);
        setCanvasSize({w,h}); setImage(im); setRect(null); setCrop(null); setShowCrop(true);
        requestAnimationFrame(()=>drawImage(im,w,h));
      };
      im.src=String(reader.result);
    };
    reader.readAsDataURL(file);
  }
  function drawImage(im=image,w=canvasSize.w,h=canvasSize.h) {
    const canvas=canvasRef.current;
    if(!canvas||!im)return;
    canvas.width=w; canvas.height=h;
    const ctx=canvas.getContext("2d");
    if(ctx)ctx.drawImage(im,0,0,w,h);
  }
  function point(e:React.PointerEvent<HTMLCanvasElement>) {
    const c=canvasRef.current!,b=c.getBoundingClientRect();
    return {x:(e.clientX-b.left)*c.width/b.width,y:(e.clientY-b.top)*c.height/b.height};
  }
  function redrawSelection() {
    if(!image)return;
    drawImage(image);
    const c=canvasRef.current,ctx=c?.getContext("2d");
    if(c&&ctx&&rect){ctx.fillStyle="rgba(0,160,110,.15)";ctx.strokeStyle="#00a06e";ctx.lineWidth=3;ctx.fillRect(rect.x,rect.y,rect.w,rect.h);ctx.strokeRect(rect.x,rect.y,rect.w,rect.h);}
  }
  useEffect(()=>{if(showCrop&&image)redrawSelection();},[rect,showCrop,image]);
  function saveCrop() {
    const c=canvasRef.current;
    if(!c||!rect||rect.w<8||rect.h<8)return;
    const out=document.createElement("canvas");
    out.width=Math.round(rect.w);out.height=Math.round(rect.h);
    out.getContext("2d")!.drawImage(c,rect.x,rect.y,rect.w,rect.h,0,0,out.width,out.height);
    setCrop(out.toDataURL("image/jpeg",.92));
  }
  async function savePhoto() {
    if(!active||!image||!crop)return;
    const full=document.createElement("canvas");
    const scale=Math.min(1,1200/image.width);
    full.width=Math.round(image.width*scale);full.height=Math.round(image.height*scale);
    full.getContext("2d")!.drawImage(image,0,0,full.width,full.height);
    const id=keyOf(active.row.excelRow,active.col);
    const record:PhotoRecord={
      id,excelRow:active.row.excelRow,col:active.col,no:active.row.no,name:active.row.name,
      car:TARGET_LABELS[TARGET_COLS.indexOf(active.col)],
      original:full.toDataURL("image/jpeg",.78),crop,text:photos[id]?.text||"",
      createdAt:photos[id]?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString()
    };
    try {await putRecord(record);setPhotos(old=>({...old,[id]:record}));setShowCrop(false);setActive(null);setMessage("사진 원본과 선택 영역을 스마트폰에 저장했습니다.");}
    catch {setMessage("저장 실패: 스마트폰 저장공간이 부족하거나 브라우저 저장이 차단됐을 수 있습니다.");}
  }
  async function runOCR() {
    const pending=photoList.filter(p=>!p.text.trim());
    if(!pending.length){setMessage("변환할 사진이 없습니다.");return;}
    setOcrRunning(true);setMessage("OCR 변환 중입니다. 화면을 닫지 마세요.");
    let worker:any;
    try {
      worker=await createWorker("eng");
      for(const p of pending) {
        const result=await worker.recognize(dataUrlBlob(p.crop));
        const updated={...p,text:(result.data.text||"").replace(/\s+/g," ").trim(),updatedAt:new Date().toISOString()};
        await putRecord(updated);
        setPhotos(old=>({...old,[p.id]:updated}));
      }
      setMessage("OCR 변환이 끝났습니다. 결과를 원본 사진과 대조하고 직접 수정하세요.");
    } catch(e) {setMessage("OCR 변환 실패: "+String(e));}
    finally {if(worker)await worker.terminate();setOcrRunning(false);}
  }
  async function updateText(p:PhotoRecord,value:string) {
    const updated={...p,text:value,updatedAt:new Date().toISOString()};
    setPhotos(old=>({...old,[p.id]:updated}));
    try{await putRecord(updated);}catch{setMessage("수정 내용을 저장하지 못했습니다.");}
  }
  async function removePhoto(id:string) {
    if(!confirm("이 셀의 사진과 OCR 기록을 삭제할까요?"))return;
    await deleteRecord(id);
    setPhotos(old=>{const next={...old};delete next[id];return next;});
  }
  async function exportExcel() {
    if(!sourceWorkbook){setMessage("먼저 원본 엑셀 로그북을 불러오세요.");setTab("source");return;}
    try {
      const wb=new ExcelJS.Workbook();await wb.xlsx.load(sourceWorkbook);
      const ws=wb.getWorksheet("Rev.B");if(!ws)throw new Error("Rev.B 시트가 없습니다.");
      for(const p of photoList) {
        const cell=ws.getCell(p.excelRow,p.col);
        const existing=String(cell.text??"").trim();
        if(existing && existing.toUpperCase()!=="NA" && existing!==p.text.trim()) {
          // Preserve existing non-empty values; only fill blank cells.
          continue;
        }
        if(p.text.trim())cell.value=p.text.trim();
      }
      let result=wb.getWorksheet("OCR 변환 결과");
      if(result)wb.removeWorksheet(result.id);
      result=wb.addWorksheet("OCR 변환 결과");
      result.addRow(["로그북 행","B열 No.","장치명","대상 위치","대상 셀","OCR/확정 시리얼번호","촬영일시","수정일시"]);
      photoList.forEach(p=>result!.addRow([p.excelRow,p.no,p.name,p.car,`Rev.B!${String.fromCharCode(64+p.col)}${p.excelRow}`,p.text,p.createdAt,p.updatedAt]));
      result.getRow(1).font={bold:true};
      result.columns=[{width:12},{width:14},{width:36},{width:26},{width:18},{width:30},{width:24},{width:24}];
      const buffer=await wb.xlsx.writeBuffer();
      const blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
      const url=URL.createObjectURL(blob);
      const a=document.createElement("a");a.href=url;a.download=fileName.replace(/\.xlsx?$/i,"")+"_시리얼결과.xlsx";a.click();
      setTimeout(()=>URL.revokeObjectURL(url),2000);
      setMessage("엑셀 결과 파일을 생성했습니다. 사진 원본은 엑셀에 포함하지 않았습니다.");
    } catch(e){setMessage("엑셀 저장 실패: "+String(e));}
  }

  const visible=rows.filter(r=>
    (!query||(r.name+" "+r.no).toLowerCase().includes(query.toLowerCase())) &&
    (filter==="all"||(filter==="missing"&&TARGET_COLS.some((c,i)=>r.targets[i].toUpperCase()!=="NA"&&!photos[keyOf(r.excelRow,c)]))||
    (filter==="saved"&&TARGET_COLS.some(c=>photos[keyOf(r.excelRow,c)])))
  );
  return <><header className="top"><div><h1>철도차량 장치 시리얼 관리</h1><small>Rev.B 로그북 · 사진 원본과 OCR 결과 분리 · 스마트폰 저장</small></div><span className="private">LOCAL DATA</span></header>
    <main className="wrap">
      <section className="panel"><div className="toolbar">
        <label className="button primary"><FileSpreadsheet size={17}/> 로그북 엑셀 불러오기<input ref={inputRef} hidden type="file" <input ref={inputRef} hidden type="file" onChange={e=>{const file=e.target.files?.[0];if(file)void importWorkbook(file);e.currentTarget.value="";}}/> onChange={e=>e.target.files?.[0]&&importWorkbook(e.target.files[0])}/></label>
        <span className="muted">{fileName}</span>
        <button className="button" onClick={()=>getAllRecords().then(list=>setPhotos(Object.fromEntries(list.map(p=>[p.id,p]))))}><Database size={16}/> 저장기록 다시 불러오기</button>
      </div>{message&&<p className="message">{message}</p>}
      <p className="hint">B열과 K~P열은 참고용입니다. Q~V열만 입력 대상으로 처리합니다. NA는 촬영 대상에서 제외합니다. 기존 값은 자동으로 덮어쓰지 않습니다.</p></section>
      <section className="stats"><div><b>{total}</b><span>입력 대상 셀</span></div><div><b>{saved}</b><span>사진 등록</span></div><div><b>{converted}</b><span>OCR 변환</span></div><div><b>{duplicateCount}</b><span>중복 의심 항목</span></div></section>
      <nav className="tabs"><button className={tab==="source"?"active":""} onClick={()=>setTab("source")}>사진 원본 목록</button><button className={tab==="ocr"?"active":""} onClick={()=>setTab("ocr")}>텍스트 변환 목록</button></nav>
      {tab==="source"?<section className="panel"><div className="toolbar"><b>Rev.B · Q~V 입력 대상</b>
        <select value={filter} onChange={e=>setFilter(e.target.value)}><option value="all">전체 행</option><option value="missing">미등록 포함</option><option value="saved">사진 등록 행</option></select>
        <div className="search"><Search size={16}/><input value={query} onChange={e=>setQuery(e.target.value)} placeholder="장치명 / B열 번호 검색"/></div></div>
        <div className="table-wrap"><table><thead><tr><th rowSpan={2}>B열 No.</th><th rowSpan={2}>Equipment Name</th><th rowSpan={2}>Car</th><th rowSpan={2}>기자재</th><th colSpan={6}>K~P · 기존 참고값</th><th colSpan={6}>Q~V · 촬영 등록</th></tr>
        <tr>{["K","L","M","N","O","P",...TARGET_LABELS].map(x=><th key={x}>{x}</th>)}</tr></thead><tbody>
        {visible.map(r=><tr key={r.excelRow}><td>{r.no}</td><td className="name">{r.name}</td><td>{r.car}</td><td>{r.maker}</td>
          {r.examples.map((v,i)=><td className="example" key={i}>{v}</td>)}
          {TARGET_COLS.map((c,i)=>{const v=r.targets[i],p=photos[keyOf(r.excelRow,c)],isNA=v.toUpperCase()==="NA";return <td key={c} className={isNA?"na":""}>{isNA?"NA":<div className="cell-action"><button className={"plus "+(p?"has":"")} title={p?"재촬영":"사진 촬영"} onClick={()=>startCapture(r,c)}>+</button>{p&&<img className="thumb" src={p.crop} alt="선택 영역"/>}</div>}</td>;})}
        </tr>)}</tbody></table></div></section>:<section className="panel"><div className="toolbar"><b>텍스트 변환 결과 · 직접 수정 가능</b>
          <button className="button primary" onClick={runOCR} disabled={ocrRunning||!saved}><ScanText size={17}/>{ocrRunning?"변환 중...":"사진 전체 텍스트 변환"}</button>
          <button className="button green" onClick={exportExcel}><Download size={17}/> 엑셀 다운로드</button></div>
          <div className="table-wrap"><table><thead><tr><th>행</th><th>B열 No.</th><th>장치명</th><th>대상 위치</th><th>OCR 결과</th><th>선택 사진</th><th>관리</th></tr></thead><tbody>
            {photoList.map(p=><tr key={p.id}><td>{p.excelRow}</td><td>{p.no}</td><td>{p.name}</td><td>{p.car}</td>
              <td><input className="ocr-input" value={p.text} placeholder="OCR 변환 전 / 직접 입력 가능" onChange={e=>updateText(p,e.target.value)}/></td>
              <td><img className="thumb large" src={p.crop} alt="선택 영역"/></td>
              <td><button className="icon-button" onClick={()=>removePhoto(p.id)} title="기록 삭제"><Trash2 size={16}/></button></td>
            </tr>)}</tbody></table></div>
        </section>}
      <p className="footer">주의: 사진과 OCR 데이터는 현재 스마트폰 브라우저의 로컬 저장소에 저장됩니다. 브라우저 데이터 삭제, 기기 초기화, 저장공간 정리 시 사라질 수 있으므로 중요한 작업은 정기적으로 내보내기/백업해야 합니다.</p>
    </main>
    {showCrop&&<div className="overlay"><section className="dialog"><div className="dialog-head"><div><b>{active?.row.name} · {active?TARGET_LABELS[TARGET_COLS.indexOf(active.col)]:""}</b><p>사진에서 시리얼번호 영역을 손가락으로 드래그해 선택하세요.</p></div><button className="button" onClick={()=>setShowCrop(false)}>닫기</button></div>
      <canvas ref={canvasRef} className="crop-canvas" onPointerDown={e=>{const p=point(e);setDrag(p);setRect({x:p.x,y:p.y,w:0,h:0});}} onPointerMove={e=>{if(!drag)return;const p=point(e);setRect({x:Math.min(drag.x,p.x),y:Math.min(drag.y,p.y),w:Math.abs(p.x-drag.x),h:Math.abs(p.y-drag.y)});}} onPointerUp={()=>setDrag(null)} onPointerCancel={()=>setDrag(null)}/>
      <div className="toolbar"><button className="button" onClick={()=>{setRect(null);setCrop(null);drawImage();}}><RefreshCw size={16}/> 다시 선택</button><button className="button primary" onClick={saveCrop}>선택 영역 자르기</button></div>
      {crop&&<div className="preview"><p>저장할 번호 영역</p><img src={crop} alt="자른 영역"/><button className="button green" onClick={savePhoto}><Save size={16}/> 원본 및 선택 영역 저장</button></div>}
    </section></div>}
    <input ref={cameraRef} hidden type="file" accept="image/*" capture="environment" onChange={e=>loadPhoto(e.target.files?.[0])}/>
  </>;
}
