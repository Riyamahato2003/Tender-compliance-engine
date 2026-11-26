"use client";

import { useEffect, useRef, useState } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";

type Candidate = { id: string; page: number; text: string; x: number; y: number; w: number; h: number; checked: boolean; include: boolean };
const MAX_BYTES = 4 * 1024 * 1024;
const MAX_PAGES = 30;
const MAX_ROWS = 250;
const sampleLines = [
  "Measurement range: 0 to 100 kPa.",
  "Accuracy: within 0.5% of full scale.",
  "Operating temperature: 10 to 40 degrees C.",
  "Power supply: 230 V AC, 50 Hz.",
  "Supplier shall provide calibration certificate.",
  "Warranty: minimum 24 months.",
  "Installation and operator training shall be included.",
  "Provide user manual and maintenance instructions."
];
const panel = { background: "#fff", border: "1px solid #d8e0e8", borderRadius: 14, padding: 20 };
const button = { background: "#123d59", color: "#fff", border: 0, borderRadius: 8, padding: "11px 16px", fontWeight: 600, cursor: "pointer" };
const secondary = { ...button, background: "#eef3f6", color: "#173b52" };

export default function PublicReview() {
  const [pdf, setPdf] = useState<PDFDocumentProxy | null>(null);
  const [name, setName] = useState("");
  const [rows, setRows] = useState<Candidate[]>([]);
  const [selected, setSelected] = useState("");
  const [message, setMessage] = useState("");
  const [busy, setBusy] = useState(false);
  const [limited, setLimited] = useState(false);
  const canvas = useRef<HTMLCanvasElement>(null);
  const docRef = useRef<PDFDocumentProxy | null>(null);
  const active = rows.find(r => r.id === selected);
  const included = rows.filter(r => r.include);
  const checked = included.filter(r => r.checked).length;

  useEffect(() => () => { void docRef.current?.destroy(); }, []);
  useEffect(() => {
    if (!pdf || !active || !canvas.current) return;
    let cancelled = false;
    let task: ReturnType<Awaited<ReturnType<PDFDocumentProxy["getPage"]>>["render"]> | undefined;
    const target = canvas.current;
    void (async () => {
      try {
        const p = await pdf.getPage(active.page);
        if (cancelled) return;
        const base = p.getViewport({scale: 1});
        const view = p.getViewport({scale: Math.min(1.5, 1000 / base.width)});
        target.width = Math.ceil(view.width);
        target.height = Math.ceil(view.height);
        const ctx = target.getContext("2d");
        if (!ctx) return;
        task = p.render({canvasContext: ctx, viewport: view});
        await task.promise;
        if (cancelled) return;
        ctx.fillStyle = "rgba(245,158,11,0.30)";
        ctx.fillRect(active.x * view.width, active.y * view.height, active.w * view.width, active.h * view.height);
        ctx.strokeStyle = "#b45309";
        ctx.strokeRect(active.x * view.width, active.y * view.height, active.w * view.width, active.h * view.height);
      } catch { if (!cancelled) setMessage("Page preview could not be rendered; consult the original PDF."); }
    })();
    return () => { cancelled = true; task?.cancel(); };
  }, [pdf, active?.id]);

  async function load(file: File) {
    if (busy) return;
    if (file.size > MAX_BYTES) { setMessage("Choose a PDF no larger than 4 MB."); return; }
    setBusy(true); setMessage(""); setLimited(false);
    let next: PDFDocumentProxy | null = null;
    try {
      const lib = await import("pdfjs-dist");
      lib.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.mjs";
      next = await lib.getDocument({data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false, stopAtErrors: true}).promise;
      if (next.numPages > MAX_PAGES) throw new Error("Choose a PDF with 30 pages or fewer.");
      const found: Candidate[] = [];
      let truncated = false;
      for (let n = 1; n <= next.numPages; n++) {
        const p = await next.getPage(n);
        const v = p.getViewport({scale: 1});
        const items = (await p.getTextContent()).items;
        for (const item of items) {
          if (!("str" in item) || !item.str.trim()) continue;
          const text = item.str.trim();
          if (text.length < 8) continue;
          if (found.length >= MAX_ROWS) { truncated = true; break; }
          const [x,y] = v.convertToViewportPoint(item.transform[4], item.transform[5]);
          const h = Math.max(item.height, 8);
          found.push({id: String(found.length+1), page: n, text, x: x/v.width, y: (y-h)/v.height, w: item.width/v.width, h: h/v.height, checked:false, include:/\b(shall|must|minimum|maximum|accuracy|range|warranty|supply|temperature|calibration|provide|voltage|training|specification)\b/i.test(text)});
        }
        if (truncated) break;
      }
      if (!found.length) throw new Error("No readable text was found. Scanned PDFs are not supported in this public preview.");
      const previous = docRef.current;
      docRef.current = next; setPdf(next); next = null;
      setName(file.name); setRows(found); setSelected((found.find(r=>r.include) ?? found[0]).id); setLimited(truncated);
      if (previous) void previous.destroy();
      setMessage("Text excerpts extracted locally. Review and select each requirement before exporting.");
    } catch (e) { setMessage(e instanceof Error ? e.message : "Unable to read this PDF."); }
    finally { if (next) void next.destroy(); setBusy(false); }
  }
  async function sample() {
    const { jsPDF } = await import("jspdf");
    const d = new jsPDF();
    d.setFontSize(18); d.text("Fictional laboratory instrument tender", 16, 22);
    d.setFontSize(10); d.text("Synthetic example - not a real procurement document",16,32);
    d.setFontSize(12);
    sampleLines.forEach((s,i) => d.text(s,16,48+i*13));
    await load(new File([d.output("arraybuffer")],"sample-tender.pdf",{type:"application/pdf"}));
  }
  function toggle(id: string, field: "checked" | "include") {
    setRows(old => old.map(r=>r.id===id?{...r,[field]:!r[field]}:r));
  }
  async function exportDocx() {
    try {
      const {Document,Packer,Paragraph,Table,TableRow,TableCell,TextRun,WidthType} = await import("docx");
      const cells = (values:string[], bold=false) => values.map(text=>new TableCell({children:[new Paragraph({children:[new TextRun({text,bold})]})]}));
      const doc = new Document({sections:[{children:[
        new Paragraph({children:[new TextRun({text:"Tender Review - draft response sheet",bold:true,size:30})]}),
        new Paragraph("Source: "+name),
        new Paragraph("Rule-based portfolio preview. Excerpts may be incomplete or fragmented. Verify against the original PDF. No compliance decision is made."),
        new Table({width:{size:100,type:WidthType.PERCENTAGE},rows:[
          new TableRow({children:cells(["Source excerpt","Page","Review status","OEM compliance","Deviation / remarks"],true)}),
          ...included.map(r=>new TableRow({children:cells([r.text,String(r.page),r.checked?"Checked":"Needs review","",""])}))
        ]})
      ]}]});
      const blob=await Packer.toBlob(doc); const url=URL.createObjectURL(blob);
      const a=document.createElement("a"); a.href=url; a.download="tender-response-draft.docx"; a.click(); setTimeout(()=>URL.revokeObjectURL(url),1000);
    } catch { setMessage("Export failed. Try again."); }
  }
  function reset() {
    const old=docRef.current; docRef.current=null; setPdf(null);setName("");setRows([]);setSelected("");setMessage("");setLimited(false);if(old)void old.destroy();
  }
  return <main style={{minHeight:"100vh",background:"#f3f6f8",color:"#17354a",fontFamily:"Arial, sans-serif",padding:"24px clamp(16px,4vw,56px)"}}>
    <div style={{maxWidth:1280,margin:"auto"}}>
      <header style={{display:"flex",alignItems:"center",justifyContent:"space-between",gap:16,marginBottom:30}}>
        <div style={{display:"flex",alignItems:"center",gap:12}}><img src="/tce-mark.svg" width="38" height="38" alt=""/><strong style={{fontSize:22}}>Tender Review</strong></div>
        <a href="https://github.com/Riyamahato2003/Tender-compliance-engine" style={{color:"#125a80"}}>Source code ↗</a>
      </header>
      <section style={{...panel,background:"#123d59",color:"white",marginBottom:20}}>
        <p style={{fontSize:12,letterSpacing:2,margin:0}}>PUBLIC PORTFOLIO PREVIEW</p>
        <h1 style={{fontSize:"clamp(27px,4vw,42px)",margin:"12px 0"}}>Every requirement. Back to its source.</h1>
        <p>Extract selectable PDF text, inspect page evidence and prepare a human-reviewed OEM response sheet.</p>
        <p style={{fontSize:13,lineHeight:1.5}}>No account required. This browser-only preview uses rule-based text selection, not live AI or the full private extraction pipeline. Files stay in this tab; use non-confidential examples. Scanned PDFs and complete extraction are not supported.</p>
      </section>
      <section style={{...panel,marginBottom:20}}>
        <div style={{display:"flex",flexWrap:"wrap",gap:12,alignItems:"center"}}>
          <button disabled={busy} style={button} onClick={()=>void sample()}>Try sample tender</button>
          <label style={{...secondary,display:"inline-block"}}>Choose PDF<input aria-label="Upload tender PDF" type="file" accept="application/pdf,.pdf" disabled={busy} onChange={e=>{const f=e.target.files?.[0];if(f)void load(f);e.target.value="";}} style={{display:"block",marginTop:5,maxWidth:230}}/></label>
          {pdf&&<button disabled={busy} onClick={reset} style={secondary}>Reset</button>}
          <span style={{fontSize:13}}>4 MB · 30 pages · up to 250 text excerpts</span>
        </div>
        {busy&&<p role="status">Reading PDF in your browser…</p>}
        {message&&<p role="status" style={{fontSize:14,marginBottom:0}}>{message}</p>}
        {limited&&<p role="alert">Excerpt limit reached. This is a partial review, not complete coverage.</p>}
      </section>
      {pdf&&<><section style={{...panel,display:"flex",flexWrap:"wrap",alignItems:"center",justifyContent:"space-between",gap:12,marginBottom:20}}>
        <div><strong>{name}</strong><p style={{margin:"6px 0 0",fontSize:13}}>{pdf.numPages} pages · {rows.length} excerpts · {included.length} selected · {checked} checked</p></div>
        <button style={button} disabled={!included.length} onClick={()=>void exportDocx()}>Download DOCX draft</button>
      </section>
      <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(min(100%,340px),1fr))",gap:20,alignItems:"start"}}>
        <section style={panel}><h2 style={{fontSize:20,marginTop:0}}>Review requirements</h2><p style={{fontSize:13}}>Select excerpts to include. Click text to inspect its page. Mark checked only after reviewing the evidence.</p>
          <div style={{maxHeight:580,overflow:"auto"}}>
            {rows.map(r=><div key={r.id} style={{border:"1px solid #dbe4eb",borderLeft:r.id===selected?"4px solid #136b91":"1px solid #dbe4eb",borderRadius:8,padding:12,marginBottom:8,background:r.id===selected?"#eef7fb":"white"}}>
              <button onClick={()=>setSelected(r.id)} style={{background:"none",border:0,textAlign:"left",color:"#17354a",padding:0,cursor:"pointer",width:"100%"}}><small>Page {r.page} · {r.checked?"Checked":"Needs review"}</small><p style={{fontSize:14,margin:"6px 0",overflowWrap:"anywhere"}}>{r.text}</p></button>
              <div style={{display:"flex",gap:16,fontSize:13}}><label><input type="checkbox" checked={r.include} onChange={()=>toggle(r.id,"include")}/> Include</label><label><input type="checkbox" checked={r.checked} onChange={()=>toggle(r.id,"checked")}/> Checked</label></div>
            </div>)}
          </div>
        </section>
        <section style={panel}><h2 style={{fontSize:20,marginTop:0}}>Source evidence · page {active?.page}</h2><p style={{fontSize:13}}>Approximate text highlight, derived from PDF coordinates. Check the actual source for context.</p><canvas ref={canvas} aria-label="Selected source PDF page" style={{width:"100%",height:"auto",border:"1px solid #dbe4eb"}}/><p style={{fontSize:13,overflowWrap:"anywhere"}}>{active?.text}</p></section>
      </div></>}
      {!pdf&&<section style={panel}><h2>How it works</h2><p>1. Load a synthetic example or your own readable PDF.</p><p>2. Select text excerpts and verify them against the highlighted page.</p><p>3. Export a draft DOCX with blank OEM response fields.</p></section>}
      <footer style={{fontSize:12,color:"#64748b",marginTop:24}}>Independent engineering portfolio demonstration · Human review required · No paid AI calls</footer>
    </div>
  </main>;
}
