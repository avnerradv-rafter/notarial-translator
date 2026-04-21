import { useState, useRef, useCallback } from "react";

// ===== FILE READERS =====
function readTxt(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(new Error("שגיאה בקריאת הקובץ"));
    r.readAsText(file, "UTF-8");
  });
}

function readPdf(file, onProgress) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = async () => {
      try {
        // Load pdf.js into a hidden iframe to avoid conflicts
        const pdfData = new Uint8Array(r.result);
        
        // Dynamic script loading
        if (!window._pdfjs) {
          onProgress("טוען מנוע PDF...");
          await new Promise((res, rej) => {
            const s = document.createElement("script");
            s.src = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
            s.onload = () => {
              window._pdfjs = window.pdfjsLib;
              window._pdfjs.GlobalWorkerOptions.workerSrc = 
                "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
              res();
            };
            s.onerror = () => rej(new Error("לא הצלחתי לטעון מנוע PDF"));
            document.head.appendChild(s);
          });
        }
        
        onProgress("פותח PDF...");
        const pdf = await window._pdfjs.getDocument({ data: pdfData }).promise;
        const pages = [];
        for (let i = 1; i <= pdf.numPages; i++) {
          onProgress(`קורא עמוד ${i} מתוך ${pdf.numPages}...`);
          const page = await pdf.getPage(i);
          const content = await page.getTextContent();
          const pageText = content.items.map((item) => item.str).join(" ");
          pages.push(pageText);
        }
        resolve(pages.join("\n\n"));
      } catch (e) {
        reject(e);
      }
    };
    r.onerror = () => reject(new Error("שגיאה בקריאת הקובץ"));
    r.readAsArrayBuffer(file);
  });
}

function readDocx(file, onProgress) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = async () => {
      try {
        if (!window.mammoth) {
          onProgress("טוען מנוע Word...");
          await new Promise((res, rej) => {
            const s = document.createElement("script");
            s.src = "https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js";
            s.onload = res;
            s.onerror = () => rej(new Error("לא הצלחתי לטעון מנוע Word"));
            document.head.appendChild(s);
          });
        }
        onProgress("קורא מסמך Word...");
        const result = await window.mammoth.extractRawText({ arrayBuffer: r.result });
        resolve(result.value);
      } catch (e) {
        reject(e);
      }
    };
    r.onerror = () => reject(new Error("שגיאה בקריאת הקובץ"));
    r.readAsArrayBuffer(file);
  });
}

// ===== HTML BUILDER =====
function splitText(raw) {
  const clean = raw.replace(/\r\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  const sents = clean.split(/(?<=[.!?;:\n])\s*/);
  const out = [];
  let cur = "";
  for (const s of sents) {
    if (cur.length + s.length > 280 && cur) { out.push(cur.trim()); cur = s; }
    else cur += (cur ? " " : "") + s;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

function buildHtml(name, chunks) {
  return `<!DOCTYPE html>
<html lang="he" dir="rtl"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1">
<title>הודעה קולית</title>
<style>*{box-sizing:border-box;margin:0;padding:0}body{font-family:-apple-system,sans-serif;background:#000;color:#fff;min-height:100vh;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:24px;text-align:center}h1{font-size:22px;margin-bottom:6px}.s{font-size:14px;color:#888;margin-bottom:32px}#B{width:200px;height:200px;border-radius:50%;border:5px solid #0ead69;background:rgba(14,173,105,.1);color:#0ead69;font-size:80px;cursor:pointer;display:flex;align-items:center;justify-content:center;margin:0 auto 20px;-webkit-tap-highlight-color:transparent;transition:all .3s}#B:active{transform:scale(.93)}#B.P{border-color:#e94560;background:rgba(233,69,96,.1);color:#e94560}#T{font-size:20px;font-weight:700;margin-bottom:14px;min-height:28px}.bar{width:90%;max-width:320px;height:10px;background:#111;border-radius:5px;overflow:hidden;margin:0 auto 10px}.fil{height:100%;background:linear-gradient(90deg,#0ead69,#06d6a0);border-radius:5px;transition:width .5s;width:0}.inf{font-size:13px;color:#555}.row{display:flex;gap:12px;justify-content:center;margin-top:20px}.cb{width:52px;height:52px;border-radius:50%;border:2px solid #333;background:#111;color:#fff;font-size:22px;cursor:pointer;display:flex;align-items:center;justify-content:center}.cb:active{background:#333}.nt{margin-top:30px;font-size:12px;color:#444;max-width:280px}</style></head><body>
<h1>🔊 ${name}, לחץ לשמוע</h1>
<p class="s">הודעה מעו"ד אבנר רפטר</p>
<div id="B" onclick="tog()">▶</div><div id="T">לחץ על הכפתור</div>
<div class="bar"><div class="fil" id="F"></div></div><div class="inf" id="I"></div>
<div class="row"><div class="cb" onclick="bk()">⏭</div><div class="cb" onclick="st()">⏹</div><div class="cb" onclick="fw()">⏮</div></div>
<div class="nt">עובד בלי אינטרנט</div>
<script>var D=${JSON.stringify(chunks)},x=0,on=0;
function say(i){if(i>=D.length){on=0;x=0;up();document.getElementById("T").textContent="✅ הסתיים";return}speechSynthesis.cancel();x=i;var u=new SpeechSynthesisUtterance(D[i]);u.lang="he-IL";u.rate=0.85;var v=speechSynthesis.getVoices().find(function(g){return g.lang.indexOf("he")===0});if(v)u.voice=v;u.onend=function(){if(on)setTimeout(function(){say(i+1)},600)};on=1;up();speechSynthesis.speak(u)}
function tog(){if(on){speechSynthesis.pause();on=0;up()}else if(speechSynthesis.paused){speechSynthesis.resume();on=1;up()}else say(x)}
function st(){speechSynthesis.cancel();on=0;x=0;up();document.getElementById("T").textContent="לחץ על הכפתור"}
function fw(){var i=Math.min(x+1,D.length-1);speechSynthesis.cancel();if(on)say(i);else{x=i;up()}}
function bk(){var i=Math.max(x-1,0);speechSynthesis.cancel();if(on)say(i);else{x=i;up()}}
function up(){var b=document.getElementById("B");if(on){b.innerHTML="⏸";b.className="P";document.getElementById("T").textContent="🔊 מקריא..."}else{b.innerHTML="▶";b.className=""}document.getElementById("F").style.width=((x+1)/D.length*100)+"%";document.getElementById("I").textContent="חלק "+(x+1)+" מתוך "+D.length}
speechSynthesis.getVoices();if(speechSynthesis.onvoiceschanged!==undefined)speechSynthesis.onvoiceschanged=function(){speechSynthesis.getVoices()};setInterval(function(){if(on&&!speechSynthesis.speaking&&!speechSynthesis.paused)say(x)},5000)</script></body></html>`;
}

// ===== MAIN APP =====
export default function App() {
  const [step, setStep] = useState(1);
  const [text, setText] = useState("");
  const [name, setName] = useState("");
  const [phone, setPhone] = useState("");
  const [email, setEmail] = useState("");
  const [fName, setFName] = useState("");
  const [loading, setLoading] = useState(false);
  const [loadMsg, setLoadMsg] = useState("");
  const [blob, setBlob] = useState(null);
  const [bUrl, setBUrl] = useState(null);
  const [showWaGuide, setShowWaGuide] = useState(false);
  const [showMailGuide, setShowMailGuide] = useState(false);
  const fRef = useRef(null);

  const onFile = useCallback(async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    setFName(f.name);
    setLoading(true);
    setLoadMsg("קורא קובץ...");
    
    const ext = f.name.split(".").pop().toLowerCase();
    
    try {
      let result = "";
      if (ext === "pdf") {
        result = await readPdf(f, setLoadMsg);
      } else if (ext === "docx") {
        result = await readDocx(f, setLoadMsg);
      } else {
        result = await readTxt(f);
      }
      
      result = result.replace(/\r\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
      if (result && result.length > 2) {
        setText(result);
      } else {
        alert("לא הצלחתי לחלץ טקסט מהקובץ.\nנסה להדביק את הטקסט ידנית.");
      }
    } catch (err) {
      alert("שגיאה: " + err.message + "\nנסה להדביק את הטקסט ידנית.");
    }
    setLoading(false);
  }, []);

  const create = () => {
    if (!text.trim()) return;
    const chunks = splitText(text);
    const html = buildHtml(name.trim() || "לקוח/ה", chunks);
    const b = new Blob([html], { type: "text/html;charset=utf-8" });
    setBlob(b);
    setBUrl(URL.createObjectURL(b));
    setStep(2);
  };

  const downloadFile = () => {
    const a = document.createElement("a");
    a.href = bUrl;
    a.download = "הקראה_" + (name || "מסמך") + ".html";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  };

  const sendWA = async () => {
    const file = new File([blob], "הקראה_" + (name || "מסמך") + ".html", { type: "text/html" });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: "הקראה" }); return; } catch {}
    }
    downloadFile();
    setShowWaGuide(true);
    const num = phone.replace(/[^0-9]/g, "");
    setTimeout(() => {
      window.open(num ? "https://web.whatsapp.com/send?phone=" + num : "https://web.whatsapp.com", "_blank");
    }, 800);
  };

  const sendMail = async () => {
    const file = new File([blob], "הקראה_" + (name || "מסמך") + ".html", { type: "text/html" });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: "הקראה" }); return; } catch {}
    }
    downloadFile();
    setShowMailGuide(true);
    setTimeout(() => {
      window.location.href = "mailto:" + (email || "") + "?subject=" + encodeURIComponent("הקראת מסמך מעו\"ד אבנר רפטר") + "&body=" + encodeURIComponent("שלום,\n\nמצורף קובץ הקראה. פתח את הקובץ ולחץ על ▶ כדי לשמוע.\n\nבברכה,\nאבנר רפטר, עו\"ד");
    }, 800);
  };

  const back = () => { setStep(1); setBlob(null); setBUrl(null); setShowWaGuide(false); setShowMailGuide(false); };

  const C = { bg: "#06080f", card: "#0f1219", brd: "#1e2535", grn: "#0ead69", dim: "#6b7b8d", vdim: "#3d4663" };
  const inp = { width: "100%", padding: "13px 14px", borderRadius: 12, border: "1px solid " + C.brd, background: C.card, color: "#fff", fontSize: 16, fontFamily: "inherit", outline: "none" };

  return (
    <div dir="rtl" style={{ minHeight: "100vh", background: C.bg, color: "#e2e8f0", fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif", padding: "20px 16px" }}>
      <div style={{ maxWidth: 500, margin: "0 auto" }}>
        <div style={{ textAlign: "center", marginBottom: 28 }}>
          <div style={{ fontSize: 48 }}>🔊</div>
          <h1 style={{ fontSize: 26, fontWeight: 800, margin: "8px 0 4px" }}>מחולל הקראות</h1>
          <p style={{ fontSize: 14, color: C.dim }}>העלה קובץ → צור הקלטה → שלח ללקוח</p>
        </div>

        {/* ===== STEP 1 ===== */}
        {step === 1 && (
          <div>
            <div style={{ fontSize: 14, color: C.dim, marginBottom: 6, fontWeight: 600 }}>שם הנמען</div>
            <input value={name} onChange={e => setName(e.target.value)} placeholder="לדוגמה: צ'יקו" style={{ ...inp, marginBottom: 16 }} />

            <div style={{ fontSize: 14, color: C.dim, marginBottom: 6, fontWeight: 600 }}>העלה קובץ</div>
            <div onClick={() => { if (!loading) fRef.current?.click(); }}
              style={{ border: "2px dashed " + C.brd, borderRadius: 16, padding: "24px 16px", textAlign: "center", cursor: loading ? "wait" : "pointer", marginBottom: 16, background: "rgba(14,173,105,0.03)", opacity: loading ? 0.6 : 1 }}>
              {loading ? (
                <>
                  <div style={{ width: 36, height: 36, border: "3px solid " + C.brd, borderTopColor: C.grn, borderRadius: "50%", animation: "spin .8s linear infinite", margin: "0 auto 8px" }} />
                  <style>{`@keyframes spin{to{transform:rotate(360deg)}}`}</style>
                  <div style={{ fontSize: 14, color: C.dim }}>{loadMsg}</div>
                </>
              ) : (
                <>
                  <div style={{ fontSize: 40, marginBottom: 6 }}>📄</div>
                  <div style={{ fontSize: 16, fontWeight: 600 }}>{fName || "לחץ לבחור קובץ"}</div>
                  <div style={{ fontSize: 13, color: C.vdim, marginTop: 4 }}>PDF · Word (DOCX) · TXT</div>
                </>
              )}
            </div>
            <input ref={fRef} type="file" accept=".pdf,.docx,.txt,.text" style={{ display: "none" }} onChange={onFile} />

            <div style={{ textAlign: "center", color: C.vdim, fontSize: 14, margin: "12px 0" }}>— או הדבק טקסט —</div>

            <textarea value={text} onChange={e => setText(e.target.value)} placeholder="הדבק כאן את הטקסט..." rows={8}
              style={{ ...inp, minHeight: 180, resize: "vertical", lineHeight: 1.8, marginBottom: 8 }} />

            {text.trim() && <div style={{ fontSize: 13, color: C.vdim, marginBottom: 14 }}>{text.trim().split(/\s+/).length} מילים</div>}

            <button onClick={create} disabled={!text.trim()}
              style={{ width: "100%", padding: 18, borderRadius: 16, border: "none", background: text.trim() ? "linear-gradient(135deg, #0ead69, #06845a)" : C.brd, color: text.trim() ? "#fff" : "#555", fontSize: 20, fontWeight: 800, cursor: text.trim() ? "pointer" : "default", fontFamily: "inherit" }}>
              🎙️ צור הקלטה
            </button>
          </div>
        )}

        {/* ===== STEP 2 ===== */}
        {step === 2 && (
          <div>
            <div style={{ background: C.card, borderRadius: 20, padding: 28, border: "1px solid " + C.brd, marginBottom: 20, textAlign: "center" }}>
              <div style={{ fontSize: 56, marginBottom: 10 }}>✅</div>
              <div style={{ fontSize: 22, fontWeight: 800 }}>מוכן לשליחה</div>
              {name && <div style={{ fontSize: 15, color: C.grn, marginTop: 4 }}>עבור {name}</div>}
              <div style={{ fontSize: 13, color: C.vdim, marginTop: 8 }}>{text.trim().split(/\s+/).length} מילים · עובד בלי אינטרנט</div>
            </div>

            <button onClick={downloadFile} style={{ width: "100%", padding: 18, borderRadius: 16, border: "none", background: "linear-gradient(135deg, #0ead69, #06845a)", color: "#fff", fontSize: 18, fontWeight: 800, cursor: "pointer", fontFamily: "inherit", marginBottom: 14 }}>
              ⬇️ הורד קובץ
            </button>

            {/* WhatsApp */}
            <div style={{ background: C.card, borderRadius: 16, padding: 18, border: "1px solid " + C.brd, marginBottom: 12 }}>
              <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 12 }}>💬 שלח בוואטסאפ</div>
              <div style={{ display: "flex", gap: 10 }}>
                <input type="tel" dir="ltr" placeholder="+972 54-720-4060" value={phone} onChange={e => setPhone(e.target.value)} style={{ ...inp, flex: 1 }} />
                <button onClick={sendWA} style={{ padding: "14px 24px", borderRadius: 12, border: "none", background: "#25d366", color: "#fff", fontSize: 16, fontWeight: 700, cursor: "pointer", fontFamily: "inherit" }}>שלח</button>
              </div>
              {showWaGuide && (
                <div style={{ marginTop: 12, padding: 14, background: "rgba(37,211,102,0.1)", borderRadius: 12, border: "1px solid rgba(37,211,102,0.3)" }}>
                  <div style={{ fontSize: 14, fontWeight: 700, color: "#25d366", marginBottom: 8 }}>📋 הקובץ ירד. עכשיו:</div>
                  <div style={{ fontSize: 14, lineHeight: 2 }}>1. WhatsApp Web נפתח בטאב חדש<br/>2. לחץ 📎 בצ'אט<br/>3. בחר את הקובץ שירד<br/>4. שלח</div>
                </div>
              )}
            </div>

            {/* Email */}
            <div style={{ background: C.card, borderRadius: 16, padding: 18, border: "1px solid " + C.brd, marginBottom: 14 }}>
              <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 12 }}>✉️ שלח באימייל</div>
              <div style={{ display: "flex", gap: 10 }}>
                <input type="email" dir="ltr" placeholder="email@example.com" value={email} onChange={e => setEmail(e.target.value)} style={{ ...inp, flex: 1 }} />
                <button onClick={sendMail} style={{ padding: "14px 24px", borderRadius: 12, border: "none", background: "#3b82f6", color: "#fff", fontSize: 16, fontWeight: 700, cursor: "pointer", fontFamily: "inherit" }}>שלח</button>
              </div>
              {showMailGuide && (
                <div style={{ marginTop: 12, padding: 14, background: "rgba(59,130,246,0.1)", borderRadius: 12, border: "1px solid rgba(59,130,246,0.3)" }}>
                  <div style={{ fontSize: 14, fontWeight: 700, color: "#3b82f6", marginBottom: 8 }}>📋 הקובץ ירד. עכשיו:</div>
                  <div style={{ fontSize: 14, lineHeight: 2 }}>1. חלון מייל נפתח<br/>2. צרף את הקובץ שירד<br/>3. שלח</div>
                </div>
              )}
            </div>

            <div style={{ fontSize: 13, color: C.vdim, textAlign: "center", lineHeight: 1.7, marginBottom: 16 }}>
              הנמען פותח את הקובץ → לוחץ ▶ → שומע הכל בעברית
            </div>

            <button onClick={back} style={{ width: "100%", padding: 16, borderRadius: 14, border: "1px solid " + C.brd, background: "transparent", color: C.dim, fontSize: 16, fontWeight: 600, cursor: "pointer", fontFamily: "inherit" }}>
              ← הקלטה חדשה
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
