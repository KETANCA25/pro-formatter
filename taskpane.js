/* =============================================================
   PRO FORMATTER MASTER — v2
   Office.js Word Add-in  |  taskpane.js
   Smart Structure Detection + Auto Numbering Engine
   ============================================================= */
'use strict';

/* ─────────────────────────────────────────────
   NUMBERING STYLE DEFINITIONS
   ───────────────────────────────────────────── */
const NUM_STYLES = {
  legal: {
    // 1.  1.1  1.1.1  1.1.1.1
    h1: (n)         => `${n}.`,
    h2: (h1,h2)     => `${h1}.${h2}.`,
    h3: (h1,h2,h3)  => `${h1}.${h2}.${h3}.`,
    h4: (h1,h2,h3,h4)=>`${h1}.${h2}.${h3}.${h4}.`,
    bullet: ['●', '○', '–', '·'],
  },
  outline: {
    // I.  A.  1.  a)
    h1: (n)         => `${toRoman(n)}.`,
    h2: (_,h2)      => `${toAlpha(h2)}.`,
    h3: (_,__,h3)   => `${h3}.`,
    h4: (_,__,___,h4)=> `${toLowerAlpha(h4)})`,
    bullet: ['●', '○', '–', '·'],
  },
  simple: {
    // 1.  a)  i.  –
    h1: (n)          => `${n}.`,
    h2: (_,h2)       => `${toLowerAlpha(h2)})`,
    h3: (_,__,h3)    => `${toRoman(h3).toLowerCase()}.`,
    h4: (_,__,___,h4)=> `–`,
    bullet: ['●', '○', '–', '·'],
  },
  bullet: {
    // All bullets, nested
    h1: ()  => '●',
    h2: ()  => '○',
    h3: ()  => '–',
    h4: ()  => '·',
    bullet: ['●', '○', '–', '·'],
  },
};

function toRoman(n) {
  const vals=[1000,900,500,400,100,90,50,40,10,9,5,4,1];
  const syms=['M','CM','D','CD','C','XC','L','XL','X','IX','V','IV','I'];
  let r=''; for(let i=0;i<vals.length;i++){while(n>=vals[i]){r+=syms[i];n-=vals[i]}} return r;
}
function toAlpha(n) {
  let r='',x=n-1;
  do{r=String.fromCharCode(65+(x%26))+r;x=Math.floor(x/26)-1;}while(x>=0);
  return r;
}
function toLowerAlpha(n){return toAlpha(n).toLowerCase();}

/* ─────────────────────────────────────────────
   STATE
   ───────────────────────────────────────────── */
let currentNumStyle = 'legal';
let lastScanResult  = null;   // cache of scanned structure

/* ─────────────────────────────────────────────
   INIT
   ───────────────────────────────────────────── */
Office.onReady(info => {
  if (info.host === Office.HostType.Word) {
    document.getElementById('btnScan').addEventListener('click', smartScan);
    document.getElementById('btnMaster').addEventListener('click', masterFormat);
    quickStats();
  }
});

/* ─────────────────────────────────────────────
   SETTINGS GETTERS
   ───────────────────────────────────────────── */
const getFont       = () => document.getElementById('fontSetting').value;
const getFontSize   = () => parseFloat(document.getElementById('fontSizeSetting').value);
const getSpacing    = () => parseFloat(document.getElementById('spacingSetting').value);
const getH1Style    = () => document.getElementById('h1Style').value;
const doAutoDetect  = () => document.getElementById('autoDetectLists').checked;
const doNumberSubs  = () => document.getElementById('numberSubheads').checked;
const doTables      = () => document.getElementById('formatTables').checked;
const doBlanks      = () => document.getElementById('removeBlankLines').checked;

function getMarginPts() {
  const v = document.getElementById('marginSetting').value;
  const i = 72;
  if (v==='normal') return {top:i,right:i,bottom:i,left:i};
  if (v==='legal')  return {top:i,right:i,bottom:i,left:i*1.25};
  if (v==='wide')   return {top:i,right:i*1.5,bottom:i,left:i*1.5};
  return {top:i,right:i,bottom:i,left:i};
}

/* ─────────────────────────────────────────────
   UI HELPERS
   ───────────────────────────────────────────── */
function setProgress(pct, step) {
  document.getElementById('progressFill').style.width = pct + '%';
  document.getElementById('progressPct').textContent  = Math.round(pct) + '%';
  document.getElementById('progressStep').textContent = step;
}
function showProgress(msg) {
  document.getElementById('progressWrap').classList.add('active');
  document.getElementById('progressLabel').textContent = msg;
  setProgress(0, 'Starting…');
}
function hideProgress() {
  document.getElementById('progressWrap').classList.remove('active');
}
function setLoading(on) {
  ['btnMaster','btnScan'].forEach(id => document.getElementById(id).disabled = on);
  document.querySelectorAll('.tool-btn').forEach(b => b.disabled = on);
  document.getElementById('mainSpinner').classList.toggle('active', on);
}
function showToast(msg, type='success') {
  const t = document.getElementById('toast');
  document.getElementById('toastMsg').textContent = msg;
  document.getElementById('toastIcon').textContent = type==='success'?'✓':type==='info'?'⬡':'✕';
  t.className = 'toast ' + type;
  t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 4000);
}
function setNumStyle(style) {
  currentNumStyle = style;
  document.querySelectorAll('.num-opt').forEach(el => el.classList.remove('active'));
  document.getElementById('num' + style.charAt(0).toUpperCase() + style.slice(1))?.classList.add('active');
}
function toggleSettings() {
  const btn  = document.getElementById('settingsToggle');
  const body = document.getElementById('settingsBody');
  const open = body.classList.toggle('open');
  btn.classList.toggle('open', open);
}
function isHeadingStyle(s) {
  const l = (s||'').toLowerCase();
  return l.startsWith('heading') || l==='title' || l==='subtitle';
}

/* ─────────────────────────────────────────────
   QUICK STATS (on load)
   ───────────────────────────────────────────── */
async function quickStats() {
  try {
    await Word.run(async ctx => {
      const body = ctx.document.body;
      body.load('paragraphs');
      const tables = body.tables; tables.load('items');
      await ctx.sync();
      body.paragraphs.load('items');
      await ctx.sync();

      let hCount=0, lCount=0;
      for(const p of body.paragraphs.items){ p.load('style,listOrNullObject'); }
      await ctx.sync();
      for(const p of body.paragraphs.items){ p.listOrNullObject.load('isNullObject'); }
      await ctx.sync();
      for(const p of body.paragraphs.items){
        if(isHeadingStyle(p.style)) hCount++;
        if(!p.listOrNullObject.isNullObject) lCount++;
      }

      document.getElementById('statParas').textContent  = body.paragraphs.items.length;
      document.getElementById('statH').textContent      = hCount;
      document.getElementById('statLists').textContent  = lCount;
      document.getElementById('statTables').textContent = tables.items.length;
      document.getElementById('statRow').style.display  = 'flex';
    });
  } catch(e) {}
}

/* ─────────────────────────────────────────────
   SMART SCAN ENGINE
   Reads document, builds structure tree,
   shows preview and stores for formatting
   ───────────────────────────────────────────── */
async function smartScan() {
  const btn = document.getElementById('btnScan');
  const sp  = document.getElementById('scanSpinner');
  btn.disabled = true; sp.classList.add('active');
  btn.querySelector('.scan-icon').classList.add('scanning');

  try {
    const result = await Word.run(async ctx => {
      const body = ctx.document.body;
      const paras = body.paragraphs;
      paras.load('items');
      const tables = body.tables; tables.load('items');
      await ctx.sync();

      for(const p of paras.items){
        p.load('style,text,alignment,leftIndent,firstLineIndent,listOrNullObject');
      }
      await ctx.sync();
      for(const p of paras.items){ p.listOrNullObject.load('isNullObject,levelTypes'); }
      await ctx.sync();

      const structure = [];
      let paraCount=0, headCount=0, listCount=0;

      for(const p of paras.items) {
        const style   = (p.style||'').toLowerCase();
        const text    = (p.text||'').trim();
        const inList  = !p.listOrNullObject.isNullObject;
        if(!text) continue;

        paraCount++;

        let type, level;
        if(style.startsWith('heading 1') || style==='heading1')       { type='h1'; level=1; headCount++; }
        else if(style.startsWith('heading 2') || style==='heading2')  { type='h2'; level=2; headCount++; }
        else if(style.startsWith('heading 3') || style==='heading3')  { type='h3'; level=3; headCount++; }
        else if(style.startsWith('heading 4') || style==='heading4')  { type='h4'; level=4; headCount++; }
        else if(style==='title')                                       { type='title'; level=0; }
        else if(inList)                                                { type='list'; level=4; listCount++; }
        else if(doAutoDetect() && looksLikeList(text))                 { type='autolist'; level=4; listCount++; }
        else                                                           { type='body'; level=5; }

        structure.push({ type, level, text: text.substring(0,60) + (text.length>60?'…':''), style: p.style });
      }

      return { structure, paraCount, headCount, listCount, tableCount: tables.items.length };
    });

    lastScanResult = result;
    renderStructurePreview(result);
    showToast(`Scanned: ${result.paraCount} paragraphs, ${result.headCount} headings detected`, 'info');
    quickStats();

  } catch(e) {
    showToast('Scan error: ' + (e.message||e), 'error');
  } finally {
    btn.disabled = false; sp.classList.remove('active');
    btn.querySelector('.scan-icon').classList.remove('scanning');
  }
}

function looksLikeList(text) {
  return /^[\-\–\•\*\►\→\✓\✔\◆\▪]\s/.test(text) ||
         /^\d+[\.\)]\s/.test(text) ||
         /^[a-z]\)\s/i.test(text) ||
         /^[ivxlcIVXLC]+\.\s/.test(text);
}

function renderStructurePreview(result) {
  const card = document.getElementById('structureCard');
  const body = document.getElementById('structureBody');
  const sub  = document.getElementById('structureSub');

  sub.textContent = `${result.headCount} headings · ${result.listCount} list items · ${result.tableCount} tables`;

  const iconMap = {
    title:    {icon:'◈', cls:'struct-h1'},
    h1:       {icon:'H1', cls:'struct-h1'},
    h2:       {icon:'H2', cls:'struct-h2'},
    h3:       {icon:'H3', cls:'struct-h3'},
    h4:       {icon:'H4', cls:'struct-h3'},
    list:     {icon:'≡',  cls:'struct-list'},
    autolist: {icon:'≈',  cls:'struct-list'},
    body:     {icon:'¶',  cls:'struct-body'},
  };

  let html='', shown=0, maxShow=30;
  for(const item of result.structure) {
    if(shown>=maxShow){ html+=`<div class="struct-item struct-more">… and ${result.structure.length-maxShow} more paragraphs</div>`; break; }
    const m = iconMap[item.type]||{icon:'·',cls:'struct-body'};
    if(item.type==='body' && shown>5 && result.headCount>0) continue; // skip body previews if lots of headings
    html+=`<div class="struct-item ${m.cls}"><span class="struct-bullet">${m.icon}</span><span>${item.text}</span></div>`;
    shown++;
  }
  body.innerHTML = html;
  card.classList.add('visible');
}

/* ─────────────────────────────────────────────
   MASTER FORMAT ENGINE
   ───────────────────────────────────────────── */
async function masterFormat() {
  setLoading(true);
  showProgress('Master formatting…');

  try {
    await Word.run(async ctx => {

      // Step 1 — Page margins
      setProgress(5, 'Setting page margins…');
      await applyMarginsCtx(ctx);
      await ctx.sync();

      // Step 2 — Load all paragraphs
      setProgress(10, 'Reading document structure…');
      const body  = ctx.document.body;
      const paras = body.paragraphs;
      paras.load('items');
      await ctx.sync();

      for(const p of paras.items){
        p.load('style,text,alignment,leftIndent,firstLineIndent,listOrNullObject,lineSpacing,spaceBefore,spaceAfter');
      }
      await ctx.sync();
      for(const p of paras.items){ p.listOrNullObject.load('isNullObject'); }
      await ctx.sync();

      // Step 3 — Classify paragraphs
      setProgress(20, 'Detecting structure…');
      const classified = classifyParagraphs(paras.items);

      // Step 4 — Build numbering counters
      setProgress(30, 'Computing numbering hierarchy…');
      const numbered = buildNumberingMap(classified);

      // Step 5 — Apply body text formatting
      setProgress(40, 'Formatting body text…');
      for(const item of classified) {
        const p = item.para;
        if(item.type==='body' || item.type==='autolist') {
          applyBodyFormat(p, item.type==='autolist');
        }
      }
      await ctx.sync();

      // Step 6 — Apply headings with numbering
      setProgress(55, 'Applying heading hierarchy & numbers…');
      for(const item of numbered) {
        if(['h1','h2','h3','h4','title'].includes(item.type)) {
          applyHeadingFormat(item.para, item.type, item.numStr, item.cleanText);
        }
      }
      await ctx.sync();

      // Step 7 — Apply list formatting
      setProgress(70, 'Formatting lists & bullets…');
      for(const item of numbered) {
        if(item.type==='list' || item.type==='autolist') {
          applyListFormat(item.para, item.listDepth||0, item.cleanText);
        }
      }
      await ctx.sync();

      // Step 8 — Tables
      if(doTables()) {
        setProgress(82, 'Formatting tables…');
        await applyAllTables(ctx);
        await ctx.sync();
      }

      // Step 9 — Remove blank lines
      if(doBlanks()) {
        setProgress(92, 'Cleaning blank lines…');
        let prev=false;
        for(const p of paras.items){
          const blank = (p.text||'').trim().length===0;
          if(blank && prev){ try{p.delete();}catch(e){} }
          prev=blank;
        }
        await ctx.sync();
      }

      setProgress(100,'Complete!');
    });

    await quickStats();
    showToast('Document fully formatted!', 'success');

  } catch(e) {
    console.error(e);
    showToast('Error: '+(e.message||e), 'error');
  } finally {
    setLoading(false);
    setTimeout(hideProgress, 1400);
  }
}

/* ─────────────────────────────────────────────
   CLASSIFY PARAGRAPHS
   ───────────────────────────────────────────── */
function classifyParagraphs(items) {
  return items.map(p => {
    const style  = (p.style||'').toLowerCase();
    const text   = (p.text||'').trim();
    const inList = !p.listOrNullObject.isNullObject;
    let type='body', level=5;

    if     (!text)                                                    type='blank';
    else if(style.startsWith('heading 1')||style==='heading1')       { type='h1'; level=1; }
    else if(style.startsWith('heading 2')||style==='heading2')       { type='h2'; level=2; }
    else if(style.startsWith('heading 3')||style==='heading3')       { type='h3'; level=3; }
    else if(style.startsWith('heading 4')||style==='heading4')       { type='h4'; level=4; }
    else if(style==='title')                                          { type='title'; level=0; }
    else if(style==='subtitle')                                       { type='subtitle'; level=0; }
    else if(inList)                                                   { type='list'; level=4; }
    else if(doAutoDetect() && looksLikeList(text))                   { type='autolist'; level=4; }
    else                                                               type='body';

    return { para: p, type, level, text };
  });
}

/* ─────────────────────────────────────────────
   BUILD NUMBERING MAP
   Assigns numbering strings to all headings
   and tracks list depth under each heading
   ───────────────────────────────────────────── */
function buildNumberingMap(classified) {
  const ns = NUM_STYLES[currentNumStyle] || NUM_STYLES.legal;
  const ctr = [0,0,0,0]; // h1,h2,h3,h4 counters
  let currentH1=0, currentH2=0, currentH3=0;
  let listDepthTracker = 0;

  return classified.map(item => {
    const text = item.text;
    let numStr='', cleanText=text, listDepth=0;

    // Strip existing number prefixes so we don't double-number
    cleanText = stripExistingNumber(cleanText);

    if(item.type==='h1') {
      ctr[0]++; ctr[1]=0; ctr[2]=0; ctr[3]=0;
      currentH1=ctr[0]; currentH2=0; currentH3=0;
      listDepthTracker=0;
      if(doNumberSubs() || getH1Style()!=='none') {
        numStr = buildH1Num(ns, ctr[0]);
      }
    }
    else if(item.type==='h2') {
      ctr[1]++; ctr[2]=0; ctr[3]=0;
      currentH2=ctr[1]; currentH3=0;
      listDepthTracker=0;
      if(doNumberSubs()) {
        numStr = ns.h2(currentH1, ctr[1]);
      }
    }
    else if(item.type==='h3') {
      ctr[2]++; ctr[3]=0;
      currentH3=ctr[2];
      listDepthTracker=0;
      if(doNumberSubs()) {
        numStr = ns.h3(currentH1, currentH2, ctr[2]);
      }
    }
    else if(item.type==='h4') {
      ctr[3]++;
      listDepthTracker=0;
      if(doNumberSubs()) {
        numStr = ns.h4(currentH1, currentH2, currentH3, ctr[3]);
      }
    }
    else if(item.type==='list'||item.type==='autolist') {
      // Detect depth by indent
      const indent = item.para.leftIndent || 0;
      if     (indent < 20)  listDepth=0;
      else if(indent < 50)  listDepth=1;
      else if(indent < 80)  listDepth=2;
      else                  listDepth=3;
    }

    return { ...item, numStr, cleanText, listDepth };
  });
}

function buildH1Num(ns, n) {
  const style = getH1Style();
  if(style==='none')   return '';
  if(style==='num')    return ns.h1(n);
  if(style==='roman')  return toRoman(n)+'.';
  if(style==='alpha')  return toAlpha(n)+'.';
  if(style==='caps')   return 'ARTICLE '+toRoman(n);
  return ns.h1(n);
}

function stripExistingNumber(text) {
  // Strip patterns like "1.", "1.1.", "I.", "A.", "ARTICLE I", "(a)", etc.
  return text
    .replace(/^(ARTICLE\s+[IVXLC]+\s*)/i, '')
    .replace(/^([IVXLC]+\.\s+)/,'')
    .replace(/^([A-Z]\.\s+)/,'')
    .replace(/^(\d+(\.\d+)*\.?\s+)/, '')
    .replace(/^(\([a-z]+\)\s+)/i, '')
    .trim();
}

/* ─────────────────────────────────────────────
   FORMAT APPLICATORS
   ───────────────────────────────────────────── */

// Body text
function applyBodyFormat(p, isList) {
  p.font.name  = getFont();
  p.font.size  = getFontSize();
  p.font.bold  = false;
  p.font.italic = false;
  p.font.color = 'auto';
  p.alignment  = isList ? Word.Alignment.left : Word.Alignment.justified;
  p.lineSpacing = getSpacing() * 12;
  p.spaceBefore = 0;
  p.spaceAfter  = 6;
  if(!isList) { p.leftIndent=0; p.firstLineIndent=0; }
}

// Headings — inject number prefix into text
function applyHeadingFormat(p, type, numStr, cleanText) {
  const H1C = '#1F3864', H2C = '#1F497D', H3C = '#2E6DA4', H4C = '#365F91';

  // Build new display text with number prefix
  const displayText = numStr ? numStr + '  ' + cleanText : cleanText;

  // Only update text if it differs (avoid thrash)
  const currentText = (p.text||'').trim();
  if(currentText !== displayText) {
    p.insertText(displayText, Word.InsertLocation.replace);
  }

  switch(type) {
    case 'title':
      p.font.set({name:'Arial',size:22,bold:true,italic:false,color:H1C,underline:Word.UnderlineType.none});
      p.alignment=Word.Alignment.center; p.spaceBefore=0; p.spaceAfter=12; break;
    case 'subtitle':
      p.font.set({name:'Arial',size:14,bold:false,italic:true,color:H2C});
      p.alignment=Word.Alignment.center; p.spaceBefore=4; p.spaceAfter=18; break;
    case 'h1':
      p.font.set({name:'Arial',size:16,bold:true,italic:false,color:H1C,underline:Word.UnderlineType.none});
      p.alignment=Word.Alignment.left; p.spaceBefore=18; p.spaceAfter=6;
      p.leftIndent=0; p.firstLineIndent=0; break;
    case 'h2':
      p.font.set({name:'Arial',size:14,bold:true,italic:false,color:H2C});
      p.alignment=Word.Alignment.left; p.spaceBefore=14; p.spaceAfter=4;
      p.leftIndent=0; p.firstLineIndent=0; break;
    case 'h3':
      p.font.set({name:'Arial',size:12,bold:true,italic:true,color:H3C});
      p.alignment=Word.Alignment.left; p.spaceBefore=10; p.spaceAfter=4;
      p.leftIndent=0; p.firstLineIndent=0; break;
    case 'h4':
      p.font.set({name:getFont(),size:getFontSize(),bold:true,italic:false,color:H4C});
      p.alignment=Word.Alignment.left; p.spaceBefore=8; p.spaceAfter=3;
      p.leftIndent:0; p.firstLineIndent=0; break;
  }
}

// List items with proper nested bullets
function applyListFormat(p, depth, cleanText) {
  const ns = NUM_STYLES[currentNumStyle] || NUM_STYLES.legal;
  const bullets = ns.bullet || ['●','○','–','·'];
  const bullet  = bullets[Math.min(depth, bullets.length-1)];

  // Strip old manual bullet if present
  const bare = cleanText.replace(/^[●○\-–•\*►→✓✔◆▪]\s*/,'').trim();
  const displayText = bullet + '  ' + bare;

  try { p.insertText(displayText, Word.InsertLocation.replace); } catch(e){}

  p.alignment      = Word.Alignment.left;
  p.lineSpacing    = getSpacing() * 12;
  p.spaceBefore    = 0;
  p.spaceAfter     = 4;
  p.font.name      = getFont();
  p.font.size      = getFontSize();
  p.font.bold      = false;
  p.font.color     = 'auto';

  // Indentation based on depth
  const baseLeft  = 36;   // ~0.5"
  const stepLeft  = 24;   // ~0.33" per level
  const hangSize  = 18;
  p.leftIndent     = baseLeft + depth * stepLeft;
  p.firstLineIndent = -hangSize;
}

/* ─────────────────────────────────────────────
   TABLE FORMATTER
   ───────────────────────────────────────────── */
async function applyAllTables(ctx) {
  const tables = ctx.document.body.tables;
  tables.load('items');
  await ctx.sync();

  for(const tbl of tables.items) {
    tbl.style = 'Table Grid';
    tbl.set({width:'100%'});
    tbl.load('rows');
    await ctx.sync();
    tbl.rows.load('items');
    await ctx.sync();

    for(let ri=0; ri<tbl.rows.items.length; ri++) {
      const row = tbl.rows.items[ri];
      row.load('cells');
      await ctx.sync();
      row.cells.load('items');
      await ctx.sync();

      for(const cell of row.cells.items) {
        cell.load('body');
        await ctx.sync();
        cell.body.load('paragraphs');
        await ctx.sync();
        cell.body.paragraphs.load('items');
        await ctx.sync();

        for(const cp of cell.body.paragraphs.items) {
          cp.font.set({name:'Arial',size:11,bold:ri===0,color:'auto'});
          cp.alignment    = Word.Alignment.left;
          cp.spaceBefore  = 0;
          cp.spaceAfter   = 0;
          cp.lineSpacing  = 12;
        }
      }
    }
  }
}

/* ─────────────────────────────────────────────
   MARGIN APPLICATOR
   ───────────────────────────────────────────── */
async function applyMarginsCtx(ctx) {
  const m    = getMarginPts();
  const twip = v => Math.round(v*20);
  const ooxml = `<w:sectPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:pgMar w:top="${twip(m.top)}" w:right="${twip(m.right)}"
             w:bottom="${twip(m.bottom)}" w:left="${twip(m.left)}"
             w:header="709" w:footer="709" w:gutter="0"/>
  </w:sectPr>`;
  ctx.document.body.insertOoxml(ooxml, Word.InsertLocation.end);
  await ctx.sync();
}

/* ─────────────────────────────────────────────
   INDIVIDUAL TOOL RUNNERS
   ───────────────────────────────────────────── */
async function runTool(tool) {
  setLoading(true);
  try {
    switch(tool) {
      case 'structure':  await masterFormat(); return; // reuse master for structure
      case 'justify':    await toolJustify();   break;
      case 'font':       await toolFont();      break;
      case 'spacing':    await toolSpacing();   break;
      case 'headings':   await toolHeadings();  break;
      case 'lists':      await toolLists();     break;
      case 'tables':     await Word.run(async ctx=>{ await applyAllTables(ctx); await ctx.sync(); }); break;
      case 'margins':    await Word.run(async ctx=>{ await applyMarginsCtx(ctx); await ctx.sync(); }); break;
      case 'pagenumbers':await toolPageNumbers(); break;
      case 'selection':  await toolSelection();  break;
    }
    showToast('Done!', 'success');
  } catch(e) {
    showToast('Error: '+(e.message||e),'error');
  } finally {
    setLoading(false);
  }
}

async function toolJustify() {
  await Word.run(async ctx => {
    const paras = ctx.document.body.paragraphs; paras.load('items'); await ctx.sync();
    for(const p of paras.items){ p.load('style,listOrNullObject'); }
    await ctx.sync();
    for(const p of paras.items){ p.listOrNullObject.load('isNullObject'); }
    await ctx.sync();
    for(const p of paras.items){
      if(isHeadingStyle(p.style)) continue;
      p.alignment = (!p.listOrNullObject.isNullObject) ? Word.Alignment.left : Word.Alignment.justified;
    }
    await ctx.sync();
  });
}

async function toolFont() {
  await Word.run(async ctx => {
    const paras = ctx.document.body.paragraphs; paras.load('items'); await ctx.sync();
    for(const p of paras.items){ p.load('style'); }
    await ctx.sync();
    for(const p of paras.items){
      if(isHeadingStyle(p.style)) continue;
      p.font.name=getFont(); p.font.size=getFontSize(); p.font.color='auto';
    }
    await ctx.sync();
  });
}

async function toolSpacing() {
  await Word.run(async ctx => {
    const paras = ctx.document.body.paragraphs; paras.load('items'); await ctx.sync();
    for(const p of paras.items){ p.load('style'); }
    await ctx.sync();
    for(const p of paras.items){
      if(isHeadingStyle(p.style)) continue;
      p.lineSpacing = getSpacing()*12; p.spaceBefore=0; p.spaceAfter=6;
    }
    await ctx.sync();
  });
}

async function toolHeadings() {
  await Word.run(async ctx => {
    const paras = ctx.document.body.paragraphs; paras.load('items'); await ctx.sync();
    for(const p of paras.items){ p.load('style,text'); }
    await ctx.sync();
    const classified = classifyParagraphs(paras.items);
    const numbered   = buildNumberingMap(classified);
    for(const item of numbered){
      if(['h1','h2','h3','h4','title'].includes(item.type)){
        applyHeadingFormat(item.para, item.type, item.numStr, item.cleanText);
      }
    }
    await ctx.sync();
  });
}

async function toolLists() {
  await Word.run(async ctx => {
    const paras = ctx.document.body.paragraphs; paras.load('items'); await ctx.sync();
    for(const p of paras.items){ p.load('style,text,leftIndent,listOrNullObject'); }
    await ctx.sync();
    for(const p of paras.items){ p.listOrNullObject.load('isNullObject'); }
    await ctx.sync();
    const classified = classifyParagraphs(paras.items);
    const numbered   = buildNumberingMap(classified);
    for(const item of numbered){
      if(item.type==='list'||item.type==='autolist'){
        applyListFormat(item.para, item.listDepth||0, item.cleanText);
      }
    }
    await ctx.sync();
  });
}

async function toolPageNumbers() {
  await Word.run(async ctx => {
    const secs = ctx.document.sections; secs.load('items'); await ctx.sync();
    for(const sec of secs.items){
      const ftr = sec.getFooter('Primary');
      ftr.load('paragraphs');
      await ctx.sync();
      ftr.paragraphs.load('items');
      await ctx.sync();
      if(ftr.paragraphs.items.length>0){
        const fp = ftr.paragraphs.items[0];
        fp.insertText('', Word.InsertLocation.replace);
        fp.alignment = Word.Alignment.center;
        fp.font.set({name:'Arial', size:10, color:'#777777'});
        // Insert "Page X of Y" via field codes
        const ooxml = `<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:rPr><w:sz w:val="20"/><w:color w:val="777777"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>
          <w:t xml:space="preserve">Page </w:t></w:r>
          <w:fldSimple xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:instr=" PAGE ">
          <w:r><w:rPr><w:sz w:val="20"/><w:color w:val="777777"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
          <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:rPr><w:sz w:val="20"/><w:color w:val="777777"/><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>
          <w:t xml:space="preserve"> of </w:t></w:r>
          <w:fldSimple xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:instr=" NUMPAGES ">
          <w:r><w:rPr><w:sz w:val="20"/><w:color w:val="777777"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>`;
        fp.insertOoxml(ooxml, Word.InsertLocation.end);
      }
    }
    await ctx.sync();
  });
}

async function toolSelection() {
  await Word.run(async ctx => {
    const sel = ctx.document.getSelection(); sel.load('paragraphs'); await ctx.sync();
    sel.paragraphs.load('items'); await ctx.sync();
    for(const p of sel.paragraphs.items){
      p.font.name=getFont(); p.font.size=getFontSize();
      p.alignment=Word.Alignment.justified;
      p.lineSpacing=getSpacing()*12;
      p.spaceBefore=0; p.spaceAfter=6;
    }
    await ctx.sync();
  });
}
