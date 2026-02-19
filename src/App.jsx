import { useState, useRef } from "react";
import * as XLSX from "xlsx";
import * as mammoth from "mammoth";

// ─── Helpers ─────────────────────────────────────────────────────────────────

function bengaliToArabic(str) {
  const map = {'০':'0','১':'1','২':'2','৩':'3','৪':'4','৫':'5','৬':'6','৭':'7','৮':'8','৯':'9'};
  return str.replace(/[০-৯]/g, d => map[d]);
}

function isContextHeader(line) {
  return /নিচের\s*(অনুচ্ছেদ|উদ্দীপক)/.test(line)
    || /অনুচ্ছেদটি\s*পড়[োে]\s+এবং/.test(line)
    || /উদ্দীপকটি\s*পড়[এেো]?\s+এবং/.test(line)
    || /উদ্দীপকটি\s*পড়[েো]/.test(line)
    || /পড়[োে]\s+এবং/.test(line)
    || /পড়ে\s+[০-৯\d]/.test(line)
    || /উদ্দীপকের\s*আলোকে/.test(line);
}

// Extract the set of question numbers the context applies to from the header line.
// e.g. "১০০ ও ১০১ নং" → Set{100,101}
//      "৬৩-৬৫ নং"    → Set{63,64,65}
//      "১৯ ও ২০ নম্বর"→ Set{19,20}
// Returns null if no numbers found (means "applies to all following questions").
function extractContextRange(line) {
  const bn = (s) => parseInt(bengaliToArabic(s));

  // Range with dash: ৬৩-৬৫ নং/নম্বর
  const rangeMatch = line.match(/([০-৯\d]+)\s*[-–]\s*([০-৯\d]+)\s*(?:নং|নম্বর)/);
  if (rangeMatch) {
    const start = bn(rangeMatch[1]), end = bn(rangeMatch[2]);
    const s = new Set();
    for (let n = start; n <= end; n++) s.add(n);
    return s;
  }

  // Comma/ও separated list: "১০০ ও ১০১ নং/নম্বর" or "১৯, ২০ নং"
  const listPattern = /([০-৯\d]+(?:\s*[,ও\s]+\s*[০-৯\d]+)*)\s*(?:নং|নম্বর)/g;
  const nums = new Set();
  let m;
  while ((m = listPattern.exec(line)) !== null) {
    const parts = m[1].split(/[\s,ও]+/).filter(Boolean);
    parts.forEach(p => { const n = bn(p); if (!isNaN(n) && n > 0 && n < 10000) nums.add(n); });
  }
  if (nums.size > 0) return nums;

  return null; // no range found — context applies to all following Qs
}

function cleanContextHeader(line) {
  const cutPattern = /\s*[০-৯\d][০-৯\d\s,ওথেকে–-]*(?:নং|নম্বর)\s*প্রশ্ন.*/;
  let cleaned = line.replace(cutPattern, '');
  cleaned = cleaned.replace(/\s*এবং\s+[০-৯\d][০-৯\d\s,ও–-]*নং.*/, '');
  cleaned = cleaned.trim().replace(/[:\s]+$/, '');
  cleaned += ' উত্তর দাও।';
  return cleaned.replace(/\s{2,}/g, ' ').trim();
}

function extractBoard(str) {
  const m = str.match(/\[([^\]]+)\]/);
  return m
    ? { board: m[1].trim(), str: str.replace(/\s*\[[^\]]+\]/g, '').trim() }
    : { board: '', str: str.trim() };
}

function buildOptions(buf) {
  const combined = buf.join(' ');
  const optMatches = [...combined.matchAll(/\([কখগঘ]\)\s*([^(]*?)(?=\([কখগঘ]\)|$)/g)];
  const opts = [];
  if (optMatches.length >= 2) {
    optMatches.forEach(m => opts.push(m[1].trim()));
  } else {
    buf.forEach(l => {
      const m = l.match(/^\([কখগঘ]\)\s*(.+)/);
      if (m) opts.push(m[1].trim());
      else if (l.trim()) opts.push(l.trim());
    });
  }
  while (opts.length < 4) opts.push('');
  return opts.slice(0, 4);
}

// ─── Main MCQ Parser ──────────────────────────────────────────────────────────
// Key insight: a question is COMPLETE once all 4 options (ক,খ,গ,ঘ) are seen.
// Anything appearing after (ঘ) on the same line belongs to the NEXT thing.
// We tokenize at the option-marker level to handle this correctly.

function parseMCQs(text) {
  const questions = [];

  // Step 1: Tokenize the entire text into segments split at option markers.
  // Each option marker (ক)(খ)(গ)(ঘ) and question numbers become split points.
  // We also split at context header keywords.
  // Strategy: split the raw text into logical "tokens" by inserting newlines
  // before every (ক), (খ), (গ), (ঘ) and before question-number patterns,
  // then process line by line.

  // Pre-process: ensure each option marker and context header is on its own line.
  // Pass 1 — insert newline before every (ক)(খ)(গ)(ঘ) that is not already at line start.
  let processed = text.replace(/([^\n])\s*\(([কখগঘ])\)/g, (_, before, opt) => `${before}\n(${opt})`);

  // Pass 2 — for every line, split off anything that appears mid-line after option content.
  // This handles both context headers AND topic labels embedded after (ঘ) option text.
  const ctxKeyword = /(নিচের\s*(?:অনুচ্ছেদ|উদ্দীপক)|অনুচ্ছেদটি\s*পড়|উদ্দীপকটি\s*পড়|উদ্দীপকের\s*আলোকে)/;
  const splitLines = [];
  for (const rawLine of processed.split('\n')) {
    const line = rawLine.trim();
    if (!line) continue;

    // Check for context keyword mid-line
    const ctxM = line.match(ctxKeyword);
    if (ctxM && ctxM.index > 0) {
      const before = line.slice(0, ctxM.index).trim();
      const after  = line.slice(ctxM.index).trim();
      if (before) splitLines.push(before);
      if (after)  splitLines.push(after);
      continue;
    }

    // For (ঘ) lines: the Word doc stores options in a 2-column table, so mammoth
    // produces tabs between the option value and any following topic label.
    // Split on tab first, then also try the roman-numeral pattern as fallback.
    if (/^\(ঘ\)/.test(line)) {
      // Tab-separated: "(ঘ) হ্যান্ড আউটস\tপাওয়ার পয়েন্ট প্রোগ্রাম..."
      if (line.includes('\t')) {
        const tabParts = line.split('\t');
        const optPart   = tabParts[0].trim();
        const topicPart = tabParts.slice(1).join(' ').trim();
        if (topicPart && /[\u0980-\u09FF]/.test(topicPart)) {
          splitLines.push(optPart);
          splitLines.push(topicPart);
          continue;
        }
      }
      // Fallback: roman-numeral option value followed by Bengali topic
      // e.g. "(ঘ) i, ii ও iii প্রেজেন্টেশন সফটওয়্যার..."
      const afterGha = line.replace(/^\(ঘ\)\s*/, '');
      const m = afterGha.match(/^((?:[ivxIVX]+|\d+)(?:\s*[,]\s*(?:[ivxIVX]+|\d+))*(?:\s*ও\s*(?:[ivxIVX]+|\d+))*)\s*([\u0980-\u09FF].*)?$/);
      if (m && m[2]) {
        splitLines.push(`(ঘ) ${m[1].trim()}`);
        splitLines.push(m[2].trim());
        continue;
      }
    }

    splitLines.push(line);
  }
  const lines = splitLines;

  const isQuestionStart  = (line) => /^[০-৯\d]+[।.]\s/.test(line);
  const isOptionLine     = (line) => /^\([কখগঘ]\)/.test(line);
  const isOptionGha      = (line) => /^\(ঘ\)/.test(line);  // last option

  // After we collect (ঘ), anything remaining on that line after the option text
  // needs to be split off. We handle this by checking: after we see (ঘ) and
  // collect its content, if there's a context header embedded, we split it.

  let activeContext  = null;
  let inContextBody  = false;
  let activeTopic    = '';
  let pendingContext = '';   // inline passage between questions, prepended to next Q
  let current        = null;
  let optionBuffer   = [];
  let optionsSeen    = new Set();

  const flushCurrent = () => {
    if (!current) return;

    const qEx  = extractBoard(current.text);
    let board  = qEx.board;
    let qText  = qEx.str;

    const inRange = activeContext &&
      (activeContext.range === null || activeContext.range.has(current.num));

    if (inRange) {
      const ctxEx = extractBoard(activeContext.body);
      if (!board && ctxEx.board) board = ctxEx.board;
      qText = activeContext.header + '\n' + ctxEx.str + '\n' + qText;
    }

    if (activeContext && activeContext.range !== null && !activeContext.range.has(current.num)) {
      activeContext = null;
    }

    current.text    = qText;
    current.board   = board;
    current.topic   = activeTopic;
    current.options = buildOptions(optionBuffer);
    questions.push(current);
    current      = null;
    optionBuffer = [];
    optionsSeen  = new Set();
  };

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];

    // ── Context header ──────────────────────────────────────────────
    if (isContextHeader(line)) {
      flushCurrent();
      // Passage body can be on the SAME line after ':' or on the NEXT lines.
      // Check if there's Bengali sentence content after the trigger phrase ends.
      // The trigger ends at the last ':' or '।' before Bengali prose begins.
      let headerLine = line;
      let inlineBody = '';
      // Find if a colon is followed by a Bengali sentence (not just whitespace)
      const colonIdx = line.lastIndexOf(':');
      if (colonIdx > 0) {
        const afterColon = line.slice(colonIdx + 1).trim();
        if (afterColon && /^[\u0980-\u09FF]/.test(afterColon)) {
          headerLine = line.slice(0, colonIdx + 1).trim();
          inlineBody = afterColon;
        }
      }
      activeContext = { header: cleanContextHeader(headerLine), body: inlineBody, range: extractContextRange(line) };
      inContextBody = true;
      continue;
    }

    // ── Accumulate context body ─────────────────────────────────────
    if (inContextBody && activeContext) {
      if (isQuestionStart(line)) {
        inContextBody = false;
        // fall through to question handling
      } else {
        // Any line while in context body goes to context, NOT topic/pendingContext
        activeContext.body += (activeContext.body ? '\n' : '') + line;
        continue;
      }
    }

    // ── New question start ──────────────────────────────────────────
    if (isQuestionStart(line)) {
      flushCurrent();
      const numMatch = line.match(/^([০-৯\d]+)/);
      const num  = numMatch ? parseInt(bengaliToArabic(numMatch[1])) : questions.length + 1;
      const qtext = line.replace(/^[০-৯\d]+[।.]\s*/, '').trim();
      // Prepend any pending inline context passage to this question
      const fullText = pendingContext ? pendingContext + '\n' + qtext : qtext;
      current     = { num, text: fullText };
      pendingContext = '';
      optionBuffer = [];
      optionsSeen  = new Set();
      continue;
    }

    // ── Option line ─────────────────────────────────────────────────
    if (current && isOptionLine(line)) {
      const optChar = line.match(/^\(([কখগঘ])\)/)?.[1];
      if (optChar) optionsSeen.add(optChar);
      optionBuffer.push(line);
      // Flush immediately after (ঘ) — question is complete.
      // This ensures the next line (topic or new question) is NOT
      // appended to this question's option buffer.
      if (optChar === 'ঘ') {
        flushCurrent();
      }
      continue;
    }

    // ── Continuation of current question body or option ─────────────
    if (current) {
      if (optionBuffer.length === 0) {
        current.text += '\n' + line;
      } else {
        optionBuffer[optionBuffer.length - 1] += ' ' + line;
      }
      continue;
    }

    // ── Between-question text: topic label OR inline context passage ─────
    // A line between questions (no active question, not a context header,
    // not an option, not a question number) is either:
    //   - A SHORT topic heading (no sentence-ending punctuation, no quotes, short)
    //   - A LONG context passage that belongs to the NEXT question
    if (!isQuestionStart(line) && !isOptionLine(line) && !isContextHeader(line)) {
      const looksLikePassage = line.includes('।') || line.includes('"') || 
                               line.includes('"') || line.includes('"') ||
                               line.length > 80;
      if (looksLikePassage) {
        // Treat as inline context — accumulate and prepend to next question
        pendingContext += (pendingContext ? '\n' : '') + line;
      } else {
        // Short heading — treat as topic label
        activeTopic = line;
      }
    }
  }

  flushCurrent();
  return questions;
}

// ─── Answer Parser ────────────────────────────────────────────────────────────

function parseAnswers(text) {
  const validSet = new Set(['ক','খ','গ','ঘ','a','b','c','d','A','B','C','D']);
  const isBengaliNum = (s) => /^[০-৯\d]+$/.test(s);
  const isAnswer     = (s) => validSet.has(s);

  const tokens = text.split(/[\s\n]+/).map(t => t.trim()).filter(Boolean);

  const answerMap = {};
  for (let i = 0; i < tokens.length; i++) {
    if (isBengaliNum(tokens[i]) && i + 1 < tokens.length && isAnswer(tokens[i + 1])) {
      answerMap[parseInt(bengaliToArabic(tokens[i]))] = tokens[i + 1].toLowerCase();
      i++;
    }
  }

  if (Object.keys(answerMap).length > 0) {
    return Object.keys(answerMap).map(Number).sort((a,b)=>a-b).map(k => answerMap[k]);
  }
  return tokens.filter(t => isAnswer(t)).map(t => t.toLowerCase());
}

function answerToIndex(ans) {
  const map = { 'ক':0, 'খ':1, 'গ':2, 'ঘ':3, 'a':0, 'b':1, 'c':2, 'd':3 };
  return map[ans] ?? -1;
}

// ─── App ──────────────────────────────────────────────────────────────────────

const STEPS = { UPLOAD:'upload', PREVIEW:'preview', ANSWERS:'answers', DONE:'done' };

export default function App() {
  const [step, setStep]               = useState(STEPS.UPLOAD);
  const [mcqText, setMcqText]         = useState('');
  const [questions, setQuestions]     = useState([]);
  const [answerText, setAnswerText]   = useState('');
  const [answerError, setAnswerError] = useState('');
  const [boardTitle, setBoardTitle]   = useState('');
  const [chapTitle, setChapTitle]     = useState('');
  const [downloadUrl, setDownloadUrl] = useState('');
  const fileRef = useRef();

  const handleParse = () => {
    const qs = parseMCQs(mcqText);
    if (qs.length === 0) { alert('No questions detected. Please check your format.'); return; }
    // DEBUG: log questions around context range
    qs.forEach(q => {
      console.log(`Q${q.num} text:`, JSON.stringify(q.text?.slice(0,100)));
    });
    setQuestions(qs);
    setStep(STEPS.PREVIEW);
  };

  const handleFile = async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const arrayBuffer = await file.arrayBuffer();
    if (file.name.endsWith('.docx')) {
      const result = await mammoth.extractRawText({ arrayBuffer });
      setMcqText(result.value);
      // DEBUG: show raw text in console
      console.log('=== RAW MAMMOTH OUTPUT ===');
      const lines = result.value.split('\n');
      lines.forEach((l, i) => {
        if (l.includes('উদ্দীপক') || l.includes('পড়ে') || l.includes('৫২') || l.includes('৫৩')) {
          console.log(`Line ${i}: ${JSON.stringify(l)}`);
        }
      });
    } else {
      setMcqText(await file.text());
    }
  };

  const handleAnswerSubmit = () => {
    const ans = parseAnswers(answerText);
    if (ans.length !== questions.length) {
      setAnswerError(`Expected ${questions.length} answers but found ${ans.length}. Please provide exactly ${questions.length} answers.`);
      return;
    }
    setAnswerError('');
    generateExcel(ans);
    setStep(STEPS.DONE);
  };

  const generateExcel = (ans) => {
    const rows = [];
    const topicRowIndices = []; // track which rows (0-based, after header) are topic rows
    let lastTopic = null;

    questions.forEach((q, i) => {
      if (q.topic && q.topic !== lastTopic) {
        topicRowIndices.push(rows.length); // record index before pushing
        rows.push({
          Board: q.topic,
          title: '',
          options_1_answer: '', options_1_is_correct: '',
          options_2_answer: '', options_2_is_correct: '',
          options_3_answer: '', options_3_is_correct: '',
          options_4_answer: '', options_4_is_correct: '',
        });
        lastTopic = q.topic;
      }

      const ai = answerToIndex(ans[i]);
      rows.push({
        Board:               q.board || boardTitle,
        title:               q.text,
        options_1_answer:    q.options[0] || '',
        options_1_is_correct: ai === 0 ? 1 : 0,
        options_2_answer:    q.options[1] || '',
        options_2_is_correct: ai === 1 ? 1 : 0,
        options_3_answer:    q.options[2] || '',
        options_3_is_correct: ai === 2 ? 1 : 0,
        options_4_answer:    q.options[3] || '',
        options_4_is_correct: ai === 3 ? 1 : 0,
      });
    });

    const ws = XLSX.utils.json_to_sheet(rows);

    // Apply merges for topic rows: merge A to J (cols 0–9).
    // Row indices in the sheet are 1-based with row 1 = header, so data rows start at 2.
    if (!ws['!merges']) ws['!merges'] = [];
    topicRowIndices.forEach(rowIdx => {
      const sheetRow = rowIdx + 1; // +1 for header row (0-based rowIdx → 1-based + header)
      ws['!merges'].push({
        s: { r: sheetRow, c: 0 },  // start: row, col A
        e: { r: sheetRow, c: 9 },  // end: col J
      });
    });

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, chapTitle || 'MCQs');
    const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
    setDownloadUrl(URL.createObjectURL(new Blob([buf], { type: 'application/octet-stream' })));
  };

  const reset = () => {
    setStep(STEPS.UPLOAD);
    setMcqText(''); setQuestions([]); setAnswerText('');
    setAnswerError(''); setDownloadUrl(''); setBoardTitle(''); setChapTitle('');
  };



  // ── Design tokens ──────────────────────────────────────────────────────────
  const C = {
    bg:       '#0a0a0a',
    surface:  '#111',
    card:     '#161616',
    border:   '#1e1e1e',
    red:      '#dc2626',
    redDark:  '#991b1b',
    redGlow:  'rgba(220,38,38,0.15)',
    white:    '#ffffff',
    offwhite: '#e8e8e8',
    muted:    '#555',
    dim:      '#333',
  };

  const styles = {
    lbl:    { display:'block', fontSize:10, color:'#555', marginBottom:7, textTransform:'uppercase', letterSpacing:'0.14em', fontFamily:'sans-serif', fontWeight:600 },
    inp:    { width:'100%', background:'#0e0e0e', border:'1px solid #1e1e1e', borderRadius:4, padding:'11px 14px', color:'#e8e8e8', fontSize:14, outline:'none', boxSizing:'border-box', fontFamily:"'Georgia','Kalpurush',serif" },
    priBtn: { background:'#dc2626', color:'#fff', border:'none', borderRadius:4, padding:'13px 32px', fontSize:14, fontWeight:700, cursor:'pointer', fontFamily:'sans-serif', letterSpacing:'0.04em', textTransform:'uppercase' },
    secBtn: { background:'transparent', color:'#555', border:'1px solid #333', borderRadius:4, padding:'11px 22px', fontSize:13, cursor:'pointer', fontFamily:'sans-serif' },
  };

  const stepList = [['1','Upload'],['2','Preview'],['3','Answers'],['4','Export']];
  const stepKeys = [STEPS.UPLOAD, STEPS.PREVIEW, STEPS.ANSWERS, STEPS.DONE];
  const curIdx   = stepKeys.indexOf(step);

  return (
    <div style={{ minHeight:'100vh', background:'#0a0a0a', color:'#e8e8e8', fontFamily:"'Georgia','Kalpurush',serif" }}>

      {/* ── Header ── */}
      <header style={{ background:'#111', borderBottom:'1px solid #1e1e1e', padding:'0 48px', display:'flex', alignItems:'center', height:56, position:'sticky', top:0, zIndex:100, gap:24 }}>
        <div style={{ display:'flex', alignItems:'center', gap:10 }}>
          <div style={{ width:30, height:30, background:'#dc2626', display:'flex', alignItems:'center', justifyContent:'center', fontSize:15, fontWeight:900, color:'#fff', borderRadius:3, flexShrink:0 }}>প</div>
          <div>
            <div style={{ fontSize:15, fontWeight:800, color:'#fff', letterSpacing:'0.02em', lineHeight:1 }}>
              প্রশ্নব্যাংক<span style={{ color:'#dc2626' }}> বিল্ডার</span>
            </div>
            <div style={{ fontSize:9, color:'#444', letterSpacing:'0.2em', textTransform:'uppercase', marginTop:2 }}>MCQ → Excel</div>
          </div>
        </div>
        <div style={{ marginLeft:'auto', display:'flex', alignItems:'center', gap:2 }}>
          {stepList.map(([n, label], idx) => {
            const active = idx === curIdx;
            const done   = idx < curIdx;
            return (
              <div key={n} style={{ display:'flex', alignItems:'center' }}>
                <div style={{ display:'flex', alignItems:'center', gap:6, padding:'5px 12px', background: active ? '#dc2626' : 'transparent', borderRadius:3 }}>
                  <span style={{ fontSize:10, fontWeight:800, color: active ? '#fff' : done ? '#dc2626' : '#555', fontFamily:'sans-serif' }}>{done ? '✓' : n}</span>
                  <span style={{ fontSize:10, color: active ? '#fff' : done ? '#999' : '#555', fontFamily:'sans-serif' }}>{label}</span>
                </div>
                {idx < 3 && <div style={{ width:20, height:1, background:'#222' }} />}
              </div>
            );
          })}
        </div>
      </header>

      <div style={{ height:2, background:'linear-gradient(90deg, #dc2626 0%, transparent 60%)' }} />

      <main style={{ maxWidth:820, margin:'0 auto', padding:'52px 24px' }}>

        {/* ══ STEP 1 ══ */}
        {step === STEPS.UPLOAD && (
          <div>
            <div style={{ marginBottom:40 }}>
              <div style={{ fontSize:10, color:'#dc2626', letterSpacing:'0.2em', textTransform:'uppercase', fontFamily:'sans-serif', fontWeight:700, marginBottom:10 }}>Step 01 — Input</div>
              <h1 style={{ fontSize:36, fontWeight:900, color:'#fff', margin:'0 0 8px', letterSpacing:'-1px', lineHeight:1 }}>MCQ আপলোড করুন</h1>
              <p style={{ color:'#555', fontSize:13, margin:0, fontFamily:'sans-serif' }}>Upload a Word document or paste your MCQ text below</p>
            </div>
            <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:16, marginBottom:20 }}>
              <div>
                <label style={styles.lbl}>Fallback Board Name</label>
                <input value={boardTitle} onChange={e=>setBoardTitle(e.target.value)} placeholder="e.g. Dhaka Board 2023" style={styles.inp} />
              </div>
              <div>
                <label style={styles.lbl}>Sheet / Chapter Title</label>
                <input value={chapTitle} onChange={e=>setChapTitle(e.target.value)} placeholder="e.g. Chapter 3 — ICT" style={styles.inp} />
              </div>
            </div>
            <div style={{ marginBottom:16 }}>
              <label style={styles.lbl}>Paste MCQ Text</label>
              <textarea value={mcqText} onChange={e=>setMcqText(e.target.value)}
                placeholder={'১। প্রশ্ন এখানে লিখুন-\n(ক) বিকল্প ক   (খ) বিকল্প খ\n(গ) বিকল্প গ   (ঘ) বিকল্প ঘ'}
                style={{ ...styles.inp, height:260, resize:'vertical', lineHeight:1.9, fontSize:14 }} />
            </div>
            <div style={{ display:'flex', alignItems:'center', gap:16, marginBottom:36 }}>
              <button onClick={()=>fileRef.current.click()} style={styles.secBtn}>↑ Upload .docx or .txt</button>
              <span style={{ color:'#333', fontFamily:'sans-serif', fontSize:12 }}>— or paste text above —</span>
              <input ref={fileRef} type="file" accept=".txt,.docx" style={{ display:'none' }} onChange={handleFile} />
            </div>
            <button onClick={handleParse} disabled={!mcqText.trim()} style={{ ...styles.priBtn, opacity: mcqText.trim() ? 1 : 0.3 }}>Parse Questions →</button>
          </div>
        )}

        {/* ══ STEP 2 ══ */}
        {step === STEPS.PREVIEW && (
          <div>
            <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', marginBottom:32 }}>
              <div>
                <div style={{ fontSize:10, color:'#dc2626', letterSpacing:'0.2em', textTransform:'uppercase', fontFamily:'sans-serif', fontWeight:700, marginBottom:10 }}>Step 02 — Review</div>
                <h1 style={{ fontSize:30, fontWeight:900, color:'#fff', margin:'0 0 6px', letterSpacing:'-0.5px' }}>প্রশ্ন প্রিভিউ</h1>
                <p style={{ color:'#555', fontSize:13, margin:0, fontFamily:'sans-serif' }}>Detected <span style={{ color:'#dc2626', fontWeight:700 }}>{questions.length} questions</span> — verify before proceeding</p>
              </div>
              <button onClick={()=>setStep(STEPS.UPLOAD)} style={styles.secBtn}>← Back</button>
            </div>
            <div style={{ border:'1px solid #1e1e1e', borderRadius:6, maxHeight:520, overflowY:'auto', marginBottom:28, background:'#111' }}>
              {questions.map((q,i) => (
                <div key={i} style={{ padding:'16px 20px', borderBottom: i<questions.length-1 ? '1px solid #1a1a1a' : 'none' }}>
                  <div style={{ display:'flex', justifyContent:'space-between', alignItems:'center', marginBottom:8 }}>
                    <span style={{ fontSize:11, fontWeight:800, color:'#dc2626', fontFamily:'sans-serif', letterSpacing:'0.05em' }}>Q{q.num}</span>
                    <div style={{ display:'flex', gap:6 }}>
                      {q.topic && <span style={{ fontSize:10, color:'#f87171', background:'rgba(220,38,38,0.1)', padding:'2px 9px', borderRadius:3, border:'1px solid rgba(220,38,38,0.2)', fontFamily:'sans-serif' }}>{q.topic.length>42?q.topic.slice(0,42)+'…':q.topic}</span>}
                      {q.board && <span style={{ fontSize:10, color:'#777', background:'#161616', padding:'2px 9px', borderRadius:3, border:'1px solid #1e1e1e', fontFamily:'sans-serif' }}>{q.board}</span>}
                    </div>
                  </div>
                  <div style={{ fontSize:13, color:'#ccc', marginBottom:10, lineHeight:1.85, whiteSpace:'pre-wrap', background:'#161616', borderRadius:4, padding:'10px 14px', borderLeft:'2px solid #dc2626' }}>{q.text}</div>
                  <div style={{ display:'grid', gridTemplateColumns:'1fr 1fr', gap:'4px 28px' }}>
                    {['ক','খ','গ','ঘ'].map((opt,oi) => (
                      <div key={oi} style={{ fontSize:12, color:'#666', fontFamily:'sans-serif' }}>
                        <span style={{ color:'#dc2626', fontWeight:700 }}>({opt})</span>{' '}{q.options[oi] || <span style={{ color:'#7f1d1d', fontStyle:'italic' }}>missing</span>}
                      </div>
                    ))}
                  </div>
                </div>
              ))}
            </div>
            <button onClick={()=>setStep(STEPS.ANSWERS)} style={styles.priBtn}>Provide Answers →</button>
          </div>
        )}

        {/* ══ STEP 3 ══ */}
        {step === STEPS.ANSWERS && (
          <div>
            <div style={{ display:'flex', justifyContent:'space-between', alignItems:'flex-start', marginBottom:32 }}>
              <div>
                <div style={{ fontSize:10, color:'#dc2626', letterSpacing:'0.2em', textTransform:'uppercase', fontFamily:'sans-serif', fontWeight:700, marginBottom:10 }}>Step 03 — Answers</div>
                <h1 style={{ fontSize:30, fontWeight:900, color:'#fff', margin:'0 0 6px', letterSpacing:'-0.5px' }}>উত্তর দিন</h1>
                <p style={{ color:'#555', fontSize:13, margin:0, fontFamily:'sans-serif' }}>Provide exactly <span style={{ color:'#dc2626', fontWeight:700 }}>{questions.length} answers</span></p>
              </div>
              <button onClick={()=>setStep(STEPS.PREVIEW)} style={styles.secBtn}>← Back</button>
            </div>
            <div style={{ background:'#111', border:'1px solid #1e1e1e', borderRadius:6, padding:'16px 20px', marginBottom:20, display:'grid', gridTemplateColumns:'1fr 1fr 1fr', gap:20 }}>
              {[['Grid format','১ গ ২ খ ৩ খ ৪ ঘ'],['Number + answer','১\nগ\n২\nখ'],['Bare answers','গ\nখ\nখ\nঘ']].map(([title,ex],ti) => (
                <div key={title} style={{ borderRight: ti<2 ? '1px solid #1e1e1e' : 'none', paddingRight: ti<2 ? 20 : 0 }}>
                  <div style={{ fontSize:9, color:'#555', textTransform:'uppercase', letterSpacing:'0.14em', marginBottom:8, fontFamily:'sans-serif', fontWeight:600 }}>{title}</div>
                  <code style={{ fontSize:12, color:'#f87171', whiteSpace:'pre', fontFamily:'monospace' }}>{ex}</code>
                </div>
              ))}
            </div>
            <textarea value={answerText} onChange={e=>setAnswerText(e.target.value)}
              placeholder="১ গ ২ খ ৩ খ ৪ ঘ ৫ খ ..."
              style={{ ...styles.inp, height:200, lineHeight:2.2, fontSize:15, marginBottom:14, fontFamily:"'Kalpurush',Georgia,monospace" }} />
            {answerError && (
              <div style={{ background:'rgba(220,38,38,0.08)', border:'1px solid #7f1d1d', borderRadius:4, padding:'12px 16px', marginBottom:18, color:'#fca5a5', fontSize:13, fontFamily:'sans-serif' }}>⚠ {answerError}</div>
            )}
            <button onClick={handleAnswerSubmit} style={styles.priBtn}>Generate Excel →</button>
          </div>
        )}

        {/* ══ STEP 4 ══ */}
        {step === STEPS.DONE && (
          <div style={{ textAlign:'center', paddingTop:64 }}>
            <div style={{ width:80, height:80, background:'#dc2626', borderRadius:'50%', display:'flex', alignItems:'center', justifyContent:'center', fontSize:36, margin:'0 auto 28px', boxShadow:'0 0 40px rgba(220,38,38,0.25)' }}>✓</div>
            <div style={{ fontSize:10, color:'#dc2626', letterSpacing:'0.2em', textTransform:'uppercase', fontFamily:'sans-serif', fontWeight:700, marginBottom:12 }}>Step 04 — Done</div>
            <h1 style={{ fontSize:36, fontWeight:900, color:'#fff', margin:'0 0 10px', letterSpacing:'-1px' }}>ডেটাবেস তৈরি!</h1>
            <p style={{ color:'#555', marginBottom:48, fontSize:14, fontFamily:'sans-serif' }}>{questions.length} questions exported with correct answer flags</p>
            <div style={{ background:'#111', border:'1px solid #1e1e1e', borderRadius:6, padding:'20px 28px', marginBottom:40, textAlign:'left', maxWidth:380, margin:'0 auto 40px', display:'inline-block' }}>
              <div style={{ fontSize:9, color:'#444', textTransform:'uppercase', letterSpacing:'0.16em', marginBottom:14, fontFamily:'sans-serif', fontWeight:600 }}>Column Structure</div>
              {['Board','title','options_1_answer','options_1_is_correct','options_2_answer','options_2_is_correct','options_3_answer','options_3_is_correct','options_4_answer','options_4_is_correct'].map((col,i) => (
                <div key={col} style={{ fontSize:12, color: i===0 ? '#dc2626' : '#555', padding:'5px 0', borderBottom:'1px solid #1a1a1a', fontFamily:'monospace' }}>{col}</div>
              ))}
            </div>
            <div style={{ display:'flex', gap:14, justifyContent:'center' }}>
              <a href={downloadUrl} download={`${chapTitle||'mcq_database'}.xlsx`} style={{ textDecoration:'none' }}>
                <button style={{ ...styles.priBtn, fontSize:15, padding:'15px 40px' }}>⬇ Download Excel</button>
              </a>
              <button onClick={reset} style={styles.secBtn}>↺ Start Over</button>
            </div>
          </div>
        )}

      </main>
    </div>
  );
}
