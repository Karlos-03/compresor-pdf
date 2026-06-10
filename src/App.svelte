<script>
  import imageCompression from 'browser-image-compression';
  import { PDFDocument, PageSizes, degrees, rgb, StandardFonts, PDFName, PDFDict } from 'pdf-lib';

  let mode = 'convert'; // 'convert' | 'edit' | 'pdf2word' | 'word2pdf'

  // ── PDF → WORD ────────────────────────────────────────────────
  let p2wFile       = null;
  let p2wStatus     = '';
  let p2wProcessing = false;

  async function pdfToWord() {
    if (!p2wFile) return;
    p2wProcessing = true;
    p2wStatus     = 'Extrayendo texto del PDF…';
    try {
      await ensurePdfJs();
      const buf    = await p2wFile.arrayBuffer();
      const pdfJs  = await window['pdfjsLib'].getDocument({ data: buf }).promise;
      const total  = pdfJs.numPages;
      let fullText = '';
      for (let i = 1; i <= total; i++) {
        p2wStatus = `Procesando página ${i} de ${total}…`;
        const pg      = await pdfJs.getPage(i);
        const content = await pg.getTextContent();
        const lines   = content.items.map(it => it.str).join(' ');
        fullText += `\n\n--- Página ${i} ---\n${lines}`;
      }
      const escXml = s => s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
      const paragraphs = fullText.split('\n').map(line =>
        `<w:p><w:r><w:t xml:space="preserve">${escXml(line)}</w:t></w:r></w:p>`
      ).join('');
      const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraphs}<w:sectPr/></w:body></w:document>`;
      const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;
      const wordRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;
      const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
      if (!window['JSZip']) {
        await new Promise((res, rej) => { const s = document.createElement('script'); s.src='https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'; s.onload=res; s.onerror=rej; document.head.appendChild(s); });
      }
      const zip = new window['JSZip']();
      zip.file('[Content_Types].xml', contentTypesXml);
      zip.file('_rels/.rels', relsXml);
      zip.file('word/document.xml', docXml);
      zip.file('word/_rels/document.xml.rels', wordRelsXml);
      const blob = await zip.generateAsync({ type:'blob', mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
      const url  = URL.createObjectURL(blob);
      const a    = document.createElement('a'); a.href=url; a.download=p2wFile.name.replace(/\.pdf$/i,'')+'.docx';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      p2wStatus = '¡Archivo .docx descargado!';
    } catch (err) { console.error(err); p2wStatus = 'Error: ' + err.message; }
    finally { p2wProcessing = false; }
  }

  // ── WORD → PDF ────────────────────────────────────────────────
  let w2pFile       = null;
  let w2pStatus     = '';
  let w2pProcessing = false;

  async function wordToPdf() {
    if (!w2pFile) return;
    w2pProcessing = true; w2pStatus = 'Leyendo documento Word…';
    try {
      if (!window['mammoth']) {
        await new Promise((res, rej) => { const s = document.createElement('script'); s.src='https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js'; s.onload=res; s.onerror=rej; document.head.appendChild(s); });
      }
      const buf    = await w2pFile.arrayBuffer();
      const result = await window['mammoth'].convertToHtml({ arrayBuffer: buf });
      w2pStatus = 'Generando PDF…';
      const parser = new DOMParser();
      const dom    = parser.parseFromString(result.value, 'text/html');
      const blocks = Array.from(dom.body.children);
      const pdfDoc = await PDFDocument.create();
      const font   = await pdfDoc.embedFont(StandardFonts.Helvetica);
      const fontB  = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
      const PAGE_W=595, PAGE_H=842, MARGIN=50, LINE_H=16, FONT_SIZE=11, TITLE_SIZE=15;
      const MAX_W = PAGE_W - MARGIN*2;
      let page = pdfDoc.addPage([PAGE_W, PAGE_H]);
      let y    = PAGE_H - MARGIN;
      function newPageIfNeeded(needed=LINE_H) { if (y-needed < MARGIN) { page=pdfDoc.addPage([PAGE_W,PAGE_H]); y=PAGE_H-MARGIN; } }
      function wrapText(text, fnt, size, maxW) {
        const words=text.split(' '); const lines=[]; let current='';
        for (const word of words) { const test=current?current+' '+word:word; if(fnt.widthOfTextAtSize(test,size)>maxW){if(current)lines.push(current);current=word;}else{current=test;} }
        if(current)lines.push(current); return lines;
      }
      for (const block of blocks) {
        const tag=block.tagName.toLowerCase(); const text=block.textContent.trim();
        if(!text){y-=LINE_H/2;continue;}
        const isH=/^h[1-3]$/.test(tag); const fnt=isH?fontB:font; const size=isH?TITLE_SIZE:FONT_SIZE; const lh=isH?LINE_H*1.4:LINE_H;
        const lines=wrapText(text,fnt,size,MAX_W);
        for(const line of lines){newPageIfNeeded(lh);page.drawText(line,{x:MARGIN,y:y-size,size,font:fnt,color:rgb(0.1,0.1,0.1)});y-=lh;}
        y-=LINE_H*0.4;
      }
      const devFont=await pdfDoc.embedFont(StandardFonts.HelveticaBold);
      pdfDoc.getPages().forEach(pg=>{const{width}=pg.getSize();pg.drawText('Desarrollado por Karlos',{x:width-155,y:30,size:11,font:devFont,color:rgb(0.9,0.3,0.2),opacity:0.9});});
      downloadPdfBytes(await pdfDoc.save(), w2pFile.name.replace(/\.(docx?|odt)$/i,'')+'.pdf');
      w2pStatus = '¡PDF descargado!';
    } catch (err) { console.error(err); w2pStatus = 'Error: ' + err.message; }
    finally { w2pProcessing = false; }
  }

  // ── CONVERTIR ─────────────────────────────────────────────────
  let files = [];
  let imagePreviews = [];
  let isProcessing = false;
  let statusMessage = '';
  let orientation = 'vertical';
  let pageSize = 'a4';
  let marginType = 'sin';

  function handleFileChange(event) {
    const selectedFiles = Array.from(event.target.files);
    files = [...files, ...selectedFiles];
    imagePreviews = files.map(f => ({ name: f.name, url: URL.createObjectURL(f) }));
    statusMessage = '';
  }

  function removeFile(index) {
    URL.revokeObjectURL(imagePreviews[index].url);
    files.splice(index, 1); files = [...files];
    imagePreviews.splice(index, 1); imagePreviews = [...imagePreviews];
  }

  $: getPaperStyle = () => {
    let padding = marginType === 'sin' ? '0px' : marginType === 'pequeno' ? '12px' : '24px';
    if (pageSize === 'ajustado') return `padding:${padding};width:auto;height:160px;`;
    let w, h;
    if (pageSize === 'a4') { w = orientation === 'vertical' ? '113px' : '160px'; h = orientation === 'vertical' ? '160px' : '113px'; }
    else { w = orientation === 'vertical' ? '123px' : '160px'; h = orientation === 'vertical' ? '160px' : '123px'; }
    return `padding:${padding};width:${w};height:${h};`;
  };

  async function generatePDF() {
    if (!files.length) return;
    isProcessing = true; statusMessage = 'Procesando...';
    try {
      const pdfDoc = await PDFDocument.create();
      const devFont = await pdfDoc.embedFont(StandardFonts.HelveticaBold); // Fuente en Negrita

      const options = { maxSizeMB: 0.1, maxWidthOrHeight: 1000, useWebWorker: true, fileType: 'image/jpeg' };
      for (const file of files) {
        const compressed = await imageCompression(file, options);
        const buf = await compressed.arrayBuffer();
        const img = await pdfDoc.embedJpg(buf);
        let dims;
        if (pageSize === 'ajustado') dims = [img.width, img.height];
        else if (pageSize === 'a4') dims = orientation === 'vertical' ? PageSizes.A4 : [PageSizes.A4[1], PageSizes.A4[0]];
        else dims = orientation === 'vertical' ? PageSizes.Letter : [PageSizes.Letter[1], PageSizes.Letter[0]];
        const page = pdfDoc.addPage([dims[0], dims[1]]);
        const { width: pw, height: ph } = page.getSize();
        let margin = marginType === 'pequeno' ? 20 : marginType === 'grande' ? 50 : 0;
        if (pageSize === 'ajustado') {
          page.drawImage(img, { x: 0, y: 0, width: pw, height: ph });
        } else {
          const scale = Math.min((pw - margin*2) / img.width, (ph - margin*2) / img.height);
          const fw = img.width * scale, fh = img.height * scale;
          page.drawImage(img, { x: (pw-fw)/2, y: (ph-fh)/2, width: fw, height: fh });
        }

        // --- FIRMA KARLOS (Más grande, más arriba y roja para asegurar que se vea) ---
        page.drawText('Desarrollado por Karlos', {
          x: pw - 155, 
          y: 30, // Separado del borde inferior
          size: 11,
          font: devFont,
          color: rgb(0.9, 0.3, 0.2), // Color rojizo
          opacity: 0.9,
        });
      }
      downloadPdfBytes(await pdfDoc.save(), 'Documento_Privado.pdf');
      statusMessage = '¡Completado!';
    } catch (e) { console.error(e); statusMessage = 'Error al procesar.'; }
    finally { isProcessing = false; }
  }

  // ── PDF.js loader ─────────────────────────────
  let pdfjsReady = false;
  async function ensurePdfJs() {
    if (pdfjsReady) return;
    if (!window['pdfjsLib']) {
      await new Promise((res, rej) => {
        const s = document.createElement('script');
        s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
        s.onload = res; s.onerror = rej;
        document.head.appendChild(s);
      });
      window['pdfjsLib'].GlobalWorkerOptions.workerSrc =
        'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }
    pdfjsReady = true;
  }

  // ── EDITOR ────────────────────────────────────────────────────
  let editPdfDoc       = null;
  let editFileName     = '';
  let editPages        = [];   
  let editStatus       = '';
  let isEditProcessing = false;
  let activeTool       = null;

  let textAnnotations = [];
  let newText         = 'Mi texto';
  let textFontSize    = 14;
  let textColor       = '#e74c3c';
  let textPositionX   = 50;
  let textPositionY   = 50;

  let watermarkText    = 'CONFIDENCIAL';
  let watermarkOpacity = 0.15;
  let watermarkColor   = '#888888';

  let pdfPassword      = '';
  let pdfOwnerPassword = '';
  let splitAfterPage   = 1;
  let mergeFile        = null;   // usado solo por el editor interno
  let compressQuality  = 'media';
  let dragIndex        = null;

  // ══════════════════════════════════════════════════════════════
  //  MÓDULO: UNIR PDFs (estilo iLovePDF — hasta 10 archivos)
  // ══════════════════════════════════════════════════════════════
  let mergeFiles      = [];
  let mergeStatus     = '';
  let mergeProcessing = false;
  let mergeDragIdx    = null;

  async function addMergeFiles(event) {
    const selected = Array.from(event.target.files);
    const remaining = 10 - mergeFiles.length;
    if (remaining <= 0) return;
    const toAdd = selected.slice(0, remaining);
    for (const file of toAdd) {
      const entry = { file, name: file.name, pageCount: '…', thumbnails: [] };
      mergeFiles = [...mergeFiles, entry];
      const idx = mergeFiles.length - 1;
      loadMergeEntry(file, idx);
    }
    event.target.value = '';
  }

  async function loadMergeEntry(file, idx) {
    try {
      await ensurePdfJs();
      const buf   = await file.arrayBuffer();
      const pdfJs = await window['pdfjsLib'].getDocument({ data: buf }).promise;
      const count = pdfJs.numPages;
      mergeFiles = mergeFiles.map((e, i) => i === idx ? { ...e, pageCount: count } : e);
      const thumbs = [];
      const limit  = Math.min(count, 3);
      for (let p = 1; p <= limit; p++) {
        const pg  = await pdfJs.getPage(p);
        const vp  = pg.getViewport({ scale: 0.35 });
        const cv  = document.createElement('canvas');
        cv.width  = Math.round(vp.width);
        cv.height = Math.round(vp.height);
        await pg.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
        thumbs.push(cv.toDataURL('image/jpeg', 0.65));
      }
      mergeFiles = mergeFiles.map((e, i) => i === idx ? { ...e, thumbnails: thumbs } : e);
    } catch (err) {
      console.warn('Error cargando entrada merge:', err);
      mergeFiles = mergeFiles.map((e, i) => i === idx ? { ...e, pageCount: '?' } : e);
    }
  }

  function removeMergeFile(idx) {
    mergeFiles = mergeFiles.filter((_, i) => i !== idx);
  }

  function handleMergeDragStart(i) { mergeDragIdx = i; }
  function handleMergeDragOver(e, i) { e.preventDefault(); }
  function handleMergeDrop(i) {
    if (mergeDragIdx === null || mergeDragIdx === i) return;
    const arr = [...mergeFiles];
    const [moved] = arr.splice(mergeDragIdx, 1);
    arr.splice(i, 0, moved);
    mergeFiles = arr;
    mergeDragIdx = null;
  }

  async function executeMerge() {
    if (mergeFiles.length < 2) { mergeStatus = 'Agrega al menos 2 PDFs.'; return; }
    mergeProcessing = true;
    mergeStatus     = 'Uniendo PDFs…';
    try {
      const finalDoc = await PDFDocument.create();
      for (let i = 0; i < mergeFiles.length; i++) {
        mergeStatus = `Procesando PDF ${i + 1} de ${mergeFiles.length}…`;
        const buf  = await mergeFiles[i].file.arrayBuffer();
        const src  = await PDFDocument.load(buf, { ignoreEncryption: true });
        const pages = await finalDoc.copyPages(src, src.getPageIndices());
        pages.forEach(p => finalDoc.addPage(p));
      }
      const devFont = await finalDoc.embedFont(StandardFonts.HelveticaBold);
      finalDoc.getPages().forEach(pg => {
        const { width } = pg.getSize();
        pg.drawText('Desarrollado por Karlos', {
          x: width - 155, y: 30, size: 11, font: devFont,
          color: rgb(0.9, 0.3, 0.2), opacity: 0.9,
        });
      });
      downloadPdfBytes(await finalDoc.save(), 'PDFs_Unidos.pdf');
      mergeStatus = '¡Listo! ' + mergeFiles.length + ' PDFs unidos correctamente.';
    } catch (err) {
      console.error(err);
      mergeStatus = 'Error: ' + err.message;
    } finally { mergeProcessing = false; }
  }

  function resetMerge() {
    mergeFiles  = [];
    mergeStatus = '';
  }

  async function loadEditPdf(event) {
    const file = event.target.files[0];
    if (!file) return;
    editFileName = file.name;
    editStatus   = 'Cargando…';
    const buf    = await file.arrayBuffer();
    editPdfDoc   = await PDFDocument.load(buf, { ignoreEncryption: true });
    const count  = editPdfDoc.getPageCount();
    editPages    = Array.from({ length: count }, (_, i) => ({
      index: i, rotation: 0, deleted: false, thumbnail: null
    }));
    textAnnotations = [];
    activeTool      = null;
    editStatus      = `PDF cargado: ${count} páginas`;
    renderThumbnails(buf, count);
  }

  async function renderThumbnails(buf, count) {
    try {
      await ensurePdfJs();
      const pdfJs = await window['pdfjsLib'].getDocument({ data: buf }).promise;
      for (let i = 0; i < count; i++) {
        const pg       = await pdfJs.getPage(i + 1);
        const vp       = pg.getViewport({ scale: 0.45 });
        const canvas   = document.createElement('canvas');
        canvas.width   = Math.round(vp.width);
        canvas.height  = Math.round(vp.height);
        await pg.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
        const dataUrl  = canvas.toDataURL('image/jpeg', 0.75);
        editPages = editPages.map(p => p.index === i ? { ...p, thumbnail: dataUrl } : p);
      }
    } catch (err) {
      console.warn('Thumbnails fallaron:', err);
    }
  }

  function toggleDeleted(idx) { editPages = editPages.map(p => p.index === idx ? { ...p, deleted: !p.deleted } : p); }
  function rotatePage(idx, deg) { editPages = editPages.map(p => p.index === idx ? { ...p, rotation: (p.rotation + deg + 360) % 360 } : p); }
  function addTextAnnotation(pageIndex) { textAnnotations = [...textAnnotations, { pageIndex, text: newText, x: textPositionX, y: textPositionY, fontSize: textFontSize, colorHex: textColor }]; }
  function removeAnnotation(i) { textAnnotations = textAnnotations.filter((_, idx) => idx !== i); }
  function handleDragStart(i) { dragIndex = i; }
  function handleDragOver(e, i) { e.preventDefault(); }
  function handleDrop(i) {
    if (dragIndex === null || dragIndex === i) return;
    const arr = [...editPages];
    const [moved] = arr.splice(dragIndex, 1);
    arr.splice(i, 0, moved);
    editPages = arr; dragIndex = null;
  }
  async function loadMergeFile(event) { mergeFile = event.target.files[0]; }
  function hexToRgb(hex) { return rgb(parseInt(hex.slice(1,3),16)/255, parseInt(hex.slice(3,5),16)/255, parseInt(hex.slice(5,7),16)/255); }

  async function applyEdits() {
    if (!editPdfDoc) return;
    isEditProcessing = true; editStatus = 'Aplicando cambios…';
    try {
      const srcBytes = await editPdfDoc.save();
      let doc = await PDFDocument.load(srcBytes);

      if (activeTool === 'merge' && mergeFile) {
        const mergeBuf = await mergeFile.arrayBuffer();
        const mergeDoc = await PDFDocument.load(mergeBuf, { ignoreEncryption: true });
        const copied   = await doc.copyPages(mergeDoc, mergeDoc.getPageIndices());
        copied.forEach(p => doc.addPage(p));
      }

      if (activeTool === 'split') {
        const docA = await PDFDocument.create();
        const docB = await PDFDocument.create();
        const all  = doc.getPages();
        const idxA = all.slice(0, splitAfterPage).map((_,i)=>i);
        const idxB = all.slice(splitAfterPage).map((_,i)=>i+splitAfterPage);
        (await docA.copyPages(doc, idxA)).forEach(p => docA.addPage(p));
        (await docB.copyPages(doc, idxB)).forEach(p => docB.addPage(p));
        downloadPdfBytes(await docA.save(), `${editFileName.replace('.pdf','')}_parte1.pdf`);
        downloadPdfBytes(await docB.save(), `${editFileName.replace('.pdf','')}_parte2.pdf`);
        editStatus = '¡PDF dividido!'; isEditProcessing = false; return;
      }

      const newDoc      = await PDFDocument.create();
      const devFont     = await newDoc.embedFont(StandardFonts.HelveticaBold);

      const activePages = editPages.filter(p => !p.deleted);
      const copied      = await newDoc.copyPages(doc, activePages.map(p => p.index));
      copied.forEach((cp, i) => {
        if (activePages[i].rotation !== 0) cp.setRotation(degrees(activePages[i].rotation));
        newDoc.addPage(cp);
      });

      if (textAnnotations.length) {
        const font = await newDoc.embedFont(StandardFonts.Helvetica);
        newDoc.getPages().forEach((page, pi) => {
          const { width, height } = page.getSize();
          textAnnotations.filter(a => a.pageIndex === pi).forEach(a => {
            page.drawText(a.text, {
              x: (a.x/100)*width, y: height-(a.y/100)*height,
              size: a.fontSize, font, color: hexToRgb(a.colorHex)
            });
          });
        });
      }

      if (activeTool === 'watermark') {
        const font = await newDoc.embedFont(StandardFonts.HelveticaBold);
        const wRgb = hexToRgb(watermarkColor);
        newDoc.getPages().forEach(page => {
          const { width, height } = page.getSize();
          page.drawText(watermarkText, {
            x: width*0.1, y: height*0.45, size: 60, font, color: wRgb,
            opacity: watermarkOpacity, rotate: degrees(45),
          });
        });
      }

      // --- FIRMA KARLOS EN EL EDITOR ---
      newDoc.getPages().forEach(page => {
        const { width, height } = page.getSize();
        page.drawText('Desarrollado por Karlos', {
          x: width - 155, 
          y: 30, 
          size: 11,
          font: devFont,
          color: rgb(0.9, 0.3, 0.2), // Color rojizo para que se vea
          opacity: 0.9,
        });
      });

      if (activeTool === 'compress') {
        const qMap = { alta: 0.85, media: 0.55, baja: 0.25 };
        const maxPxMap = { alta: 1600, media: 1000, baja: 600 };
        const quality = qMap[compressQuality] ?? 0.55;
        const maxPx = maxPxMap[compressQuality] ?? 1000;

        const compressedDoc = await PDFDocument.create();
        const srcPages = newDoc.getPages();

        for (let i = 0; i < srcPages.length; i++) {
          const srcPage = srcPages[i];
          const { width: pw, height: ph } = srcPage.getSize();
          const [copiedPage] = await compressedDoc.copyPages(newDoc, [i]);

          const resources = srcPage.node.Resources();
          const xObjects = resources ? resources.lookup(PDFName.of('XObject'), PDFDict) : null;
          const xObjNames = xObjects ? xObjects.keys() : [];
          
          let reembedded = false;

          for (const name of xObjNames) {
            try {
              const xobj = xObjects.lookup(name, PDFDict);
              if (!xobj) continue;
              
              const subtype = xobj.lookup(PDFName.of('Subtype'));
              
              // @ts-ignore (Callamos a VS Code forzadamente)
              if (subtype?.encodedName !== '/Image') continue;

              // @ts-ignore (Callamos a VS Code forzadamente)
              const rawBytes = xobj.contents ?? (typeof xobj.getContents === 'function' ? xobj.getContents() : null);
              if (!rawBytes?.length) continue;

              const imgBlob  = new Blob([rawBytes], { type: 'image/jpeg' });
              const imgUrl   = URL.createObjectURL(imgBlob);
              const img      = await new Promise((res, rej) => {
                const el = new Image();
                el.onload  = () => res(el);
                el.onerror = () => rej(new Error('decode'));
                el.src = imgUrl;
              }).catch(() => null);
              URL.revokeObjectURL(imgUrl);
              
              if (!img) continue;

              const scale  = Math.min(1, maxPx / Math.max(img.naturalWidth, img.naturalHeight));
              const cw     = Math.round(img.naturalWidth  * scale);
              const ch     = Math.round(img.naturalHeight * scale);
              const canvas = document.createElement('canvas');
              canvas.width = cw; canvas.height = ch;
              canvas.getContext('2d').drawImage(img, 0, 0, cw, ch);

              const jpegBlob = await new Promise(r => canvas.toBlob(r, 'image/jpeg', quality));
              const jpegBuf  = await jpegBlob.arrayBuffer();
              const newImg   = await compressedDoc.embedJpg(jpegBuf);

              const p = compressedDoc.addPage([pw, ph]);
              p.drawImage(newImg, { x: 0, y: 0, width: pw, height: ph });
              reembedded = true;
              break; 
            } catch (_) { }
          }

          if (!reembedded) compressedDoc.addPage(copiedPage);
        }

        downloadPdfBytes(await compressedDoc.save(), `${editFileName.replace('.pdf','')}_comprimido.pdf`);
        editStatus = '¡PDF comprimido!'; isEditProcessing = false; return;
      }

      let finalBytes = await newDoc.save();
      if (activeTool === 'password' && pdfPassword) {
        try {
          if (!window['pdfEncrypt']) {
            await new Promise((res, rej) => {
              const s = document.createElement('script');
              s.src = 'https://cdn.jsdelivr.net/npm/pdf-encrypt@1.0.2/dist/pdf-encrypt.min.js';
              s.onload = res; s.onerror = rej;
              document.head.appendChild(s);
            });
          }
          finalBytes = await window['pdfEncrypt'](finalBytes, pdfPassword, pdfOwnerPassword || pdfPassword);
          editStatus = '¡PDF protegido con contraseña!';
        } catch(encErr) {
          editStatus = '⚠️ Error al cifrar.';
        }
      }

      downloadPdfBytes(finalBytes, `${editFileName.replace('.pdf','')}_editado.pdf`);
      editStatus = '¡PDF exportado!';
    } catch(e) { console.error(e); editStatus = 'Error: ' + e.message; }
    finally { isEditProcessing = false; }
  }

  function downloadPdfBytes(bytes, filename) {
    const blob = new Blob([new Uint8Array(bytes)], { type: 'application/pdf' });
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  const TOOLS = [
    { id:'text',      icon:'✏️', label:'Añadir Texto'   },
    { id:'rotate',    icon:'🔄', label:'Rotar Páginas'  },
    { id:'delete',    icon:'🗑️', label:'Eliminar Pág.' },
    { id:'reorder',   icon:'⇅',  label:'Reordenar'      },
    { id:'merge',     icon:'🔗', label:'Fusionar PDF'   },
    { id:'split',     icon:'✂️', label:'Dividir PDF'    },
    { id:'watermark', icon:'💧', label:'Marca de agua'  },
    { id:'password',  icon:'🔒', label:'Contraseña'     },
    { id:'compress',  icon:'📦', label:'Comprimir'      },
  ];
</script>

<div class="app">
  <header class="app-header">
    <div class="brand">
      <span class="brand-icon">📄</span>
      <span class="brand-name">PDF<strong>Studio</strong></span>
    </div>
    <nav class="tabs">
      <button class="tab {mode==='convert'?'active':''}" on:click={()=>mode='convert'}>🖼️ Imágenes → PDF</button>
      <button class="tab {mode==='edit'?'active':''}"    on:click={()=>mode='edit'}>✏️ Editar PDF</button>
      <button class="tab {mode==='merge'?'active':''}"   on:click={()=>mode='merge'}>🔗 Unir PDFs</button>
    </nav>
  </header>

  {#if mode === 'convert'}
  <div class="layout">
    <main class="workspace">
      {#if files.length === 0}
        <label class="empty-state">
          <div class="empty-icon">🖼️</div>
          <p>Arrastra imágenes aquí o haz clic para subir</p>
          <span class="upload-hint">PNG, JPG · Múltiples archivos</span>
          <input type="file" accept="image/png,image/jpeg" multiple on:change={handleFileChange} />
        </label>
      {:else}
        <div class="grid-preview">
          <label class="add-more-btn" title="Añadir más">
            +
            <input type="file" accept="image/png,image/jpeg" multiple on:change={handleFileChange} style="display:none" />
          </label>
          {#each imagePreviews as preview, i}
            <div class="preview-wrapper">
              <button class="delete-btn" on:click={()=>removeFile(i)}>✕</button>
              <div class="paper-preview" style={getPaperStyle()}>
                <img src={preview.url} alt={preview.name} />
              </div>
              <span class="file-name">{preview.name}</span>
            </div>
          {/each}
        </div>
      {/if}
    </main>
    <aside class="sidebar">
      <h2>Opciones</h2>
      <div class="option-group">
        <label>Orientación</label>
        <div class="btn-group">
          <button class={orientation==='vertical'?'active':''} on:click={()=>orientation='vertical'}>Vertical</button>
          <button class={orientation==='horizontal'?'active':''} on:click={()=>orientation='horizontal'}>Horizontal</button>
        </div>
      </div>
      <div class="option-group">
        <label>Tamaño de página</label>
        <select bind:value={pageSize}>
          <option value="ajustado">Ajustado</option>
          <option value="a4">A4</option>
          <option value="letter">US Letter</option>
        </select>
      </div>
      <div class="option-group">
        <label>Margen</label>
        <div class="btn-group">
          <button class={marginType==='sin'?'active':''} on:click={()=>marginType='sin'}>Sin margen</button>
          <button class={marginType==='pequeno'?'active':''} on:click={()=>marginType='pequeno'}>Pequeño</button>
          <button class={marginType==='grande'?'active':''} on:click={()=>marginType='grande'}>Grande</button>
        </div>
      </div>
      {#if statusMessage}<p class="status-msg">{statusMessage}</p>{/if}
      <button class="action-btn" on:click={generatePDF} disabled={!files.length || isProcessing}>
        {isProcessing ? '⏳ Convirtiendo…' : '⬇️ Convertir a PDF'}
      </button>
    </aside>
  </div>

  {:else if mode === 'merge'}
  <!-- ══════════ MODO UNIR PDFs ══════════ -->
  <div class="merge-shell">
    <div class="merge-hero">
      <h1 class="merge-title">🔗 Unir PDFs</h1>
      <p class="merge-subtitle">Combina hasta <strong>10 archivos PDF</strong> en uno solo. Arrastra para reordenar.</p>
    </div>

    {#if mergeFiles.length === 0}
      <!-- Drop zone inicial -->
      <label class="merge-dropzone">
        <div class="dz-icon">📂</div>
        <p class="dz-text">Haz clic o arrastra aquí tus PDFs</p>
        <span class="dz-hint">Máximo 10 archivos · Solo .pdf</span>
        <input type="file" accept="application/pdf" multiple on:change={addMergeFiles} />
      </label>
    {:else}
      <!-- Lista de PDFs cargados -->
      <div class="merge-list">
        {#each mergeFiles as entry, i}
          <div
            class="merge-item"
            draggable="true"
            on:dragstart={()=>handleMergeDragStart(i)}
            on:dragover={(e)=>handleMergeDragOver(e,i)}
            on:drop={()=>handleMergeDrop(i)}
          >
            <!-- Número de orden -->
            <div class="merge-order">{i + 1}</div>

            <!-- Miniaturas de páginas -->
            <div class="merge-thumbs">
              {#if entry.thumbnails.length > 0}
                {#each entry.thumbnails as thumb, ti}
                  <img class="merge-thumb-img" src={thumb} alt="p{ti+1}" />
                {/each}
                {#if entry.pageCount > 3}
                  <div class="merge-thumb-more">+{entry.pageCount - 3}</div>
                {/if}
              {:else}
                <!-- Skeleton mientras carga -->
                {#each [1,2,3] as _}
                  <div class="merge-thumb-skel"><div class="skeleton-shimmer"></div></div>
                {/each}
              {/if}
            </div>

            <!-- Info del archivo -->
            <div class="merge-info">
              <span class="merge-fname">{entry.name}</span>
              <span class="merge-pages">
                {#if entry.pageCount === '…'}
                  <span class="loading-dot">Cargando…</span>
                {:else}
                  {entry.pageCount} {entry.pageCount === 1 ? 'página' : 'páginas'}
                {/if}
              </span>
            </div>

            <!-- Drag handle -->
            <div class="merge-drag-handle" title="Arrastra para reordenar">⠿</div>

            <!-- Eliminar -->
            <button class="merge-remove" on:click={()=>removeMergeFile(i)} title="Quitar">✕</button>
          </div>
        {/each}

        <!-- Añadir más (hasta 10) -->
        {#if mergeFiles.length < 10}
          <label class="merge-add-more">
            <span class="merge-add-icon">＋</span>
            <span>Añadir más PDFs ({mergeFiles.length}/10)</span>
            <input type="file" accept="application/pdf" multiple on:change={addMergeFiles} style="display:none"/>
          </label>
        {:else}
          <div class="merge-limit-msg">✓ Límite de 10 PDFs alcanzado</div>
        {/if}
      </div>

      <!-- Barra inferior de acciones -->
      <div class="merge-footer">
        {#if mergeStatus}
          <span class="merge-status">{mergeStatus}</span>
        {/if}
        <div class="merge-actions">
          <button class="merge-reset-btn" on:click={resetMerge} disabled={mergeProcessing}>
            🗑 Limpiar todo
          </button>
          <button class="merge-go-btn" on:click={executeMerge} disabled={mergeFiles.length < 2 || mergeProcessing}>
            {mergeProcessing ? '⏳ Uniendo…' : '⬇️ Unir y descargar PDF'}
          </button>
        </div>
      </div>
    {/if}
  </div>

  {:else}
  <div class="layout">
    <main class="workspace editor-workspace">
      {#if !editPdfDoc}
        <label class="empty-state">
          <div class="empty-icon">📋</div>
          <p>Carga un PDF para editarlo</p>
          <span class="upload-hint">Solo archivos .pdf</span>
          <input type="file" accept="application/pdf" on:change={loadEditPdf} />
        </label>
      {:else}
        <div class="pages-header">
          <span class="pages-title">📄 {editFileName} — {editPages.filter(p=>!p.deleted).length} páginas activas</span>
          {#if editStatus}<span class="status-msg inline">{editStatus}</span>{/if}
        </div>

        <div class="pages-grid">
          {#each editPages as page, i}
            <div
              class="page-card {page.deleted?'deleted':''} {activeTool==='reorder'?'draggable':''}"
              draggable={activeTool==='reorder'}
              on:dragstart={()=>handleDragStart(i)}
              on:dragover={(e)=>handleDragOver(e,i)}
              on:drop={()=>handleDrop(i)}
            >
              <div class="thumb-wrap" style="transform:rotate({page.rotation}deg)">
                {#if page.thumbnail}
                  <img class="thumb-img" src={page.thumbnail} alt="Pág. {page.index+1}" />
                {:else}
                  <div class="thumb-skeleton">
                    <div class="skeleton-shimmer"></div>
                    <span class="skeleton-num">{page.index+1}</span>
                  </div>
                {/if}
              </div>

              <span class="page-label">Pág. {page.index+1}</span>

              <div class="page-actions">
                {#if activeTool==='rotate'}
                  <button on:click={()=>rotatePage(page.index,-90)}>↺</button>
                  <button on:click={()=>rotatePage(page.index,90)}>↻</button>
                {/if}
                {#if activeTool==='delete'}
                  <button class="del-toggle {page.deleted?'restore':''}" on:click={()=>toggleDeleted(page.index)}>
                    {page.deleted?'↩ Restaurar':'🗑 Eliminar'}
                  </button>
                {/if}
                {#if activeTool==='text'}
                  <button on:click={()=>addTextAnnotation(page.index)}>＋ Texto</button>
                {/if}
              </div>
            </div>
          {/each}
        </div>

        {#if textAnnotations.length}
          <div class="annotations-list">
            <h4>Textos añadidos</h4>
            {#each textAnnotations as ann, i}
              <div class="ann-row">
                <span style="color:{ann.colorHex};font-size:13px">"{ann.text}"</span>
                <span class="ann-meta">Pág. {ann.pageIndex+1} · {ann.x}%/{ann.y}%</span>
                <button class="ann-del" on:click={()=>removeAnnotation(i)}>✕</button>
              </div>
            {/each}
          </div>
        {/if}
      {/if}
    </main>

    <aside class="sidebar editor-sidebar">
      {#if !editPdfDoc}
        <div class="sidebar-upload">
          <h2>Editor PDF</h2>
          <p class="sidebar-hint">Carga un PDF en el área principal para comenzar.</p>
        </div>
      {:else}
        <div class="tools-grid">
          {#each TOOLS as tool}
            <button class="tool-btn {activeTool===tool.id?'active':''}" on:click={()=>activeTool=activeTool===tool.id?null:tool.id}>
              <span class="tool-icon">{tool.icon}</span>
              <span class="tool-label">{tool.label}</span>
            </button>
          {/each}
        </div>

        {#if activeTool==='text'}
          <div class="tool-panel">
            <h3>✏️ Añadir Texto</h3>
            <label>Texto</label>
            <input type="text" bind:value={newText} placeholder="Escribe aquí…"/>
            <label>Tamaño: {textFontSize}px</label>
            <input type="range" min="8" max="72" bind:value={textFontSize}/>
            <label>Color</label><input type="color" bind:value={textColor}/>
            <label>Posición X: {textPositionX}%</label>
            <input type="range" min="0" max="95" bind:value={textPositionX}/>
            <label>Posición Y: {textPositionY}%</label>
            <input type="range" min="0" max="95" bind:value={textPositionY}/>
            <p class="tool-hint">Haz clic en "＋ Texto" sobre la página deseada.</p>
          </div>
        {:else if activeTool==='rotate'}
          <div class="tool-panel"><h3>🔄 Rotar Páginas</h3><p class="tool-hint">Usa ↺ ↻ sobre cada página (incrementos de 90°).</p></div>
        {:else if activeTool==='delete'}
          <div class="tool-panel"><h3>🗑️ Eliminar Páginas</h3><p class="tool-hint">Marca páginas a eliminar. Puedes restaurarlas antes de exportar.</p></div>
        {:else if activeTool==='reorder'}
          <div class="tool-panel"><h3>⇅ Reordenar</h3><p class="tool-hint">Arrastra y suelta las páginas para cambiar su orden.</p></div>
        {:else if activeTool==='merge'}
          <div class="tool-panel">
            <h3>🔗 Fusionar PDF</h3>
            <p class="tool-hint">El segundo PDF se añadirá al final del actual.</p>
            <label class="file-pick">
              {mergeFile?mergeFile.name:'Seleccionar segundo PDF'}
              <input type="file" accept="application/pdf" on:change={loadMergeFile} style="display:none"/>
            </label>
          </div>
        {:else if activeTool==='split'}
          <div class="tool-panel">
            <h3>✂️ Dividir PDF</h3>
            <label>Dividir después de página</label>
            <input type="number" bind:value={splitAfterPage} min="1" max={editPages.length-1}/>
            <p class="tool-hint">Se generarán dos archivos al exportar.</p>
          </div>
        {:else if activeTool==='watermark'}
          <div class="tool-panel">
            <h3>💧 Marca de agua</h3>
            <label>Texto</label><input type="text" bind:value={watermarkText}/>
            <label>Color</label><input type="color" bind:value={watermarkColor}/>
            <label>Opacidad: {Math.round(watermarkOpacity*100)}%</label>
            <input type="range" min="0.05" max="0.5" step="0.01" bind:value={watermarkOpacity}/>
          </div>
        {:else if activeTool==='password'}
          <div class="tool-panel">
            <h3>🔒 Contraseña</h3>
            <label>Contraseña de usuario</label>
            <input type="password" bind:value={pdfPassword} placeholder="Para abrir"/>
            <label>Contraseña de propietario</label>
            <input type="password" bind:value={pdfOwnerPassword} placeholder="Para edición"/>
            <p class="tool-hint">Cifrado AES-256. Genera archivo .pdfe.</p>
          </div>
        {:else if activeTool==='compress'}
          <div class="tool-panel">
            <h3>📦 Comprimir PDF</h3>
            <label>Calidad</label>
            <div class="btn-group">
              <button class={compressQuality==='alta'?'active':''} on:click={()=>compressQuality='alta'}>Alta</button>
              <button class={compressQuality==='media'?'active':''} on:click={()=>compressQuality='media'}>Media</button>
              <button class={compressQuality==='baja'?'active':''} on:click={()=>compressQuality='baja'}>Baja</button>
            </div>
            <p class="tool-hint">Rasteriza páginas como JPEG comprimido.</p>
          </div>
        {/if}

        <button class="action-btn export-btn" on:click={applyEdits} disabled={!editPdfDoc||isEditProcessing}>
          {isEditProcessing?'⏳ Exportando…':'⬇️ Exportar PDF Editado'}
        </button>
        <label class="load-other">
          📂 Cargar otro PDF
          <input type="file" accept="application/pdf" on:change={loadEditPdf} style="display:none"/>
        </label>
      {/if}
    </aside>
  </div>
  {/if}
</div>

<style>
  :global(*,*::before,*::after){box-sizing:border-box;margin:0;padding:0}
  :global(body){font-family:'Segoe UI',system-ui,sans-serif;background:#f0f2f5;color:#1a1a2e;min-height:100vh}

  .app{display:flex;flex-direction:column;height:100vh;overflow:hidden}

  .app-header{display:flex;align-items:center;gap:24px;padding:0 24px;height:56px;background:#16213e;border-bottom:2px solid #e74c3c;flex-shrink:0}
  .brand{display:flex;align-items:center;gap:8px}
  .brand-icon{font-size:22px}
  .brand-name{font-size:18px;color:#fff;font-weight:300;letter-spacing:1px}
  .brand-name strong{color:#e74c3c;font-weight:700}
  .tabs{display:flex;gap:4px;margin-left:auto}
  .tab{padding:8px 20px;border:none;border-radius:6px 6px 0 0;background:transparent;color:#aaa;cursor:pointer;font-size:14px;font-weight:500;transition:all .2s}
  .tab:hover{color:#fff;background:rgba(255,255,255,.08)}
  .tab.active{background:#e74c3c;color:#fff}

  .layout{display:flex;flex:1;overflow:hidden}
  .workspace{flex:1;padding:32px;overflow-y:auto;display:flex;flex-direction:column;align-items:center}
  .editor-workspace{align-items:stretch}

  .empty-state{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:12px;width:100%;max-width:520px;padding:60px 40px;border:2px dashed #cbd5e1;border-radius:16px;background:white;cursor:pointer;transition:all .2s;position:relative}
  .empty-state:hover{border-color:#e74c3c;background:#fff5f5}
  .empty-state input{position:absolute;inset:0;opacity:0;cursor:pointer}
  .empty-icon{font-size:48px}
  .empty-state p{font-size:16px;color:#555;text-align:center}
  .upload-hint{font-size:12px;color:#aaa}

  .grid-preview{display:flex;flex-wrap:wrap;gap:24px;justify-content:center;width:100%}
  .preview-wrapper{position:relative;display:flex;flex-direction:column;align-items:center;gap:8px;width:180px}
  .paper-preview{background:white;box-shadow:0 4px 16px rgba(0,0,0,.12);border-radius:3px;display:flex;justify-content:center;align-items:center;transition:all .3s;box-sizing:border-box;overflow:hidden}
  .paper-preview img{width:100%;height:100%;object-fit:contain}
  .file-name{font-size:11px;color:#888;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;width:100%;text-align:center}
  .delete-btn{position:absolute;top:-10px;right:-10px;background:#e74c3c;color:white;border:none;border-radius:50%;width:24px;height:24px;cursor:pointer;font-weight:bold;z-index:10;display:flex;align-items:center;justify-content:center;font-size:11px;box-shadow:0 2px 6px rgba(231,76,60,.4)}
  .add-more-btn{width:52px;height:52px;background:#e74c3c;color:white;border-radius:50%;display:flex;justify-content:center;align-items:center;font-size:26px;cursor:pointer;box-shadow:0 4px 12px rgba(231,76,60,.35);align-self:center;transition:transform .2s}
  .add-more-btn:hover{transform:scale(1.1)}

  .sidebar{width:300px;background:white;border-left:1px solid #e5e7eb;display:flex;flex-direction:column;overflow-y:auto;flex-shrink:0}
  .sidebar h2{padding:20px;font-size:17px;border-bottom:1px solid #f0f0f0;color:#16213e}
  .option-group{padding:16px 20px;border-bottom:1px solid #f5f5f5}
  .option-group label{display:block;font-size:12px;font-weight:600;color:#666;text-transform:uppercase;letter-spacing:.5px;margin-bottom:10px}
  .btn-group{display:flex;gap:8px}
  .btn-group button{flex:1;padding:8px;background:#f9fafb;border:1px solid #e5e7eb;border-radius:6px;cursor:pointer;font-size:13px;color:#555;transition:all .2s}
  .btn-group button.active{border-color:#e74c3c;color:#e74c3c;background:#fff0ef;font-weight:600}
  .btn-group button:hover:not(.active){background:#f3f4f6}
  select{width:100%;padding:9px 12px;border:1px solid #e5e7eb;border-radius:6px;font-size:13px;color:#333;outline:none;background:white}
  select:focus{border-color:#e74c3c}
  .status-msg{text-align:center;padding:10px 20px;color:#e74c3c;font-weight:600;font-size:13px}
  .status-msg.inline{padding:0;font-size:12px}
  .action-btn{margin-top:auto;background:#e74c3c;color:white;border:none;padding:18px;font-size:15px;font-weight:700;cursor:pointer;transition:background .2s;letter-spacing:.3px}
  .action-btn:hover:not(:disabled){background:#c0392b}
  .action-btn:disabled{background:#e5e7eb;cursor:not-allowed;color:#aaa}

  .editor-sidebar{width:280px}
  .sidebar-upload{padding:24px 20px}
  .sidebar-hint{font-size:13px;color:#888;margin-top:8px;line-height:1.5}
  .tools-grid{display:grid;grid-template-columns:1fr 1fr;gap:8px;padding:16px}
  .tool-btn{display:flex;flex-direction:column;align-items:center;gap:4px;padding:12px 8px;background:#f9fafb;border:1.5px solid #e5e7eb;border-radius:10px;cursor:pointer;transition:all .18s;font-size:11px;color:#444}
  .tool-btn:hover{background:#fff5f4;border-color:#e74c3c;color:#e74c3c}
  .tool-btn.active{background:#fff0ef;border-color:#e74c3c;color:#e74c3c;font-weight:700}
  .tool-icon{font-size:20px}
  .tool-label{text-align:center;line-height:1.2}
  .tool-panel{margin:0 16px 16px;padding:16px;background:#f9fafb;border:1px solid #e5e7eb;border-radius:10px;display:flex;flex-direction:column;gap:8px}
  .tool-panel h3{font-size:14px;font-weight:700;color:#16213e;margin-bottom:4px}
  .tool-panel label{font-size:12px;font-weight:600;color:#666;margin-top:4px}
  .tool-panel input[type=text],.tool-panel input[type=password],.tool-panel input[type=number]{width:100%;padding:8px 10px;border:1px solid #e5e7eb;border-radius:6px;font-size:13px;outline:none}
  .tool-panel input[type=range]{width:100%;accent-color:#e74c3c}
  .tool-hint{font-size:11px;color:#999;line-height:1.5;margin-top:4px}
  .file-pick{display:block;padding:10px 12px;background:white;border:1.5px dashed #e74c3c;border-radius:8px;cursor:pointer;font-size:12px;color:#e74c3c;text-align:center;transition:background .2s}
  .file-pick:hover{background:#fff5f4}
  .load-other{display:block;text-align:center;padding:12px;cursor:pointer;font-size:13px;color:#888;border-top:1px solid #f0f0f0;transition:color .2s}
  .load-other:hover{color:#e74c3c}
  .export-btn{margin:0 16px 8px;border-radius:8px}

  .pages-header{display:flex;align-items:center;gap:16px;flex-wrap:wrap;margin-bottom:20px;padding-bottom:12px;border-bottom:1px solid #e5e7eb}
  .pages-title{font-size:14px;font-weight:600;color:#16213e}
  .pages-grid{display:flex;flex-wrap:wrap;gap:16px}

  /* ── Page card ───────────────────────────── */
  .page-card{width:120px;display:flex;flex-direction:column;align-items:center;gap:6px;padding:10px;background:white;border-radius:10px;border:2px solid transparent;box-shadow:0 2px 8px rgba(0,0,0,.07);transition:all .2s}
  .page-card.deleted{opacity:.35;border-color:#e74c3c;background:#fff5f4}
  .page-card.draggable{cursor:grab}
  .page-card.draggable:active{cursor:grabbing}
  .page-card:hover{box-shadow:0 4px 16px rgba(0,0,0,.12);border-color:#cbd5e1}

  /* ── Thumbnail real ──────────────────────── */
  .thumb-wrap{width:88px;height:116px;border-radius:3px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.18);transition:transform .3s;flex-shrink:0}
  .thumb-img{width:100%;height:100%;object-fit:cover;display:block}

  /* ── Skeleton mientras genera ────────────── */
  .thumb-skeleton{width:100%;height:100%;background:#e8edf2;display:flex;flex-direction:column;align-items:center;justify-content:center;position:relative;overflow:hidden}
  .skeleton-shimmer{position:absolute;inset:0;background:linear-gradient(90deg,transparent 0%,rgba(255,255,255,.55) 50%,transparent 100%);animation:shimmer 1.3s infinite}
  @keyframes shimmer{0%{transform:translateX(-100%)}100%{transform:translateX(100%)}}
  .skeleton-num{font-size:20px;font-weight:700;color:#b0bec5;z-index:1}

  .page-label{font-size:11px;color:#64748b;font-weight:600}
  .page-actions{display:flex;flex-wrap:wrap;gap:4px;justify-content:center}
  .page-actions button{padding:3px 7px;font-size:11px;border:1px solid #e5e7eb;border-radius:5px;background:#f8fafc;cursor:pointer;transition:all .15s}
  .page-actions button:hover{background:#e74c3c;color:white;border-color:#e74c3c}
  .del-toggle{background:#fff5f4 !important;color:#e74c3c !important;border-color:#fca5a5 !important}
  .del-toggle.restore{background:#f0fdf4 !important;color:#16a34a !important;border-color:#86efac !important}

  .annotations-list{margin-top:24px;width:100%}
  .annotations-list h4{font-size:13px;font-weight:700;color:#555;margin-bottom:10px}
  .ann-row{display:flex;align-items:center;gap:10px;padding:8px 12px;background:white;border-radius:8px;margin-bottom:6px;box-shadow:0 1px 4px rgba(0,0,0,.06)}
  .ann-meta{font-size:11px;color:#aaa;margin-left:auto}
  .ann-del{background:none;border:none;color:#ccc;cursor:pointer;font-size:14px;padding:0 4px}
  .ann-del:hover{color:#e74c3c}

  /* ══════════ MERGE MODULE ══════════ */
  .merge-shell{flex:1;display:flex;flex-direction:column;align-items:center;padding:32px 24px 0;overflow-y:auto;gap:0}
  .merge-hero{text-align:center;margin-bottom:28px}
  .merge-title{font-size:26px;font-weight:700;color:#16213e;margin-bottom:6px}
  .merge-subtitle{font-size:14px;color:#64748b}
  .merge-subtitle strong{color:#e74c3c}

  /* Drop zone inicial */
  .merge-dropzone{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:14px;width:100%;max-width:560px;padding:60px 40px;border:2px dashed #cbd5e1;border-radius:20px;background:white;cursor:pointer;transition:all .2s;position:relative;box-shadow:0 2px 12px rgba(0,0,0,.06)}
  .merge-dropzone:hover{border-color:#e74c3c;background:#fff5f5;box-shadow:0 4px 20px rgba(231,76,60,.12)}
  .merge-dropzone input{position:absolute;inset:0;opacity:0;cursor:pointer}
  .dz-icon{font-size:52px}
  .dz-text{font-size:17px;color:#374151;font-weight:500}
  .dz-hint{font-size:12px;color:#9ca3af}

  /* Lista de archivos */
  .merge-list{width:100%;max-width:760px;display:flex;flex-direction:column;gap:10px;margin-bottom:16px}

  .merge-item{display:flex;align-items:center;gap:12px;background:white;border:1.5px solid #e5e7eb;border-radius:14px;padding:12px 14px;cursor:grab;transition:all .2s;box-shadow:0 1px 6px rgba(0,0,0,.06)}
  .merge-item:active{cursor:grabbing}
  .merge-item:hover{border-color:#e74c3c;box-shadow:0 3px 14px rgba(231,76,60,.12)}

  .merge-order{width:28px;height:28px;background:#e74c3c;color:white;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:700;flex-shrink:0}

  .merge-thumbs{display:flex;gap:5px;align-items:center;flex-shrink:0}
  .merge-thumb-img{width:38px;height:50px;object-fit:cover;border-radius:3px;border:1px solid #e5e7eb;box-shadow:0 1px 3px rgba(0,0,0,.1)}
  .merge-thumb-more{width:38px;height:50px;background:#f1f5f9;border:1px solid #e5e7eb;border-radius:3px;display:flex;align-items:center;justify-content:center;font-size:10px;font-weight:700;color:#64748b}
  .merge-thumb-skel{width:38px;height:50px;background:#e8edf2;border-radius:3px;position:relative;overflow:hidden}
  .merge-thumb-skel .skeleton-shimmer{animation:shimmer 1.3s infinite}

  .merge-info{flex:1;min-width:0;display:flex;flex-direction:column;gap:3px}
  .merge-fname{font-size:13px;font-weight:600;color:#1e293b;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .merge-pages{font-size:12px;color:#94a3b8}
  .loading-dot{color:#e74c3c}

  .merge-drag-handle{font-size:18px;color:#cbd5e1;cursor:grab;padding:0 4px;user-select:none;flex-shrink:0}
  .merge-drag-handle:hover{color:#94a3b8}

  .merge-remove{background:none;border:none;color:#cbd5e1;cursor:pointer;font-size:16px;padding:4px 6px;border-radius:6px;transition:all .15s;flex-shrink:0}
  .merge-remove:hover{background:#fef2f2;color:#e74c3c}

  .merge-add-more{display:flex;align-items:center;gap:10px;padding:14px 16px;border:1.5px dashed #e74c3c;border-radius:14px;background:#fff9f9;cursor:pointer;color:#e74c3c;font-size:14px;font-weight:500;transition:background .2s}
  .merge-add-more:hover{background:#fff0ef}
  .merge-add-icon{font-size:20px;font-weight:700}
  .merge-limit-msg{text-align:center;padding:12px;font-size:13px;color:#16a34a;font-weight:600;background:#f0fdf4;border-radius:10px;border:1px solid #bbf7d0}

  /* Footer de acciones */
  .merge-footer{width:100%;max-width:760px;display:flex;align-items:center;justify-content:space-between;gap:16px;padding:16px 0 32px;flex-wrap:wrap}
  .merge-status{font-size:13px;font-weight:600;color:#e74c3c;flex:1}
  .merge-actions{display:flex;gap:12px;margin-left:auto}
  .merge-reset-btn{padding:12px 20px;background:white;border:1.5px solid #e5e7eb;border-radius:10px;cursor:pointer;font-size:14px;color:#64748b;font-weight:500;transition:all .2s}
  .merge-reset-btn:hover:not(:disabled){border-color:#e74c3c;color:#e74c3c;background:#fff5f5}
  .merge-reset-btn:disabled{opacity:.5;cursor:not-allowed}
  .merge-go-btn{padding:12px 28px;background:#e74c3c;color:white;border:none;border-radius:10px;cursor:pointer;font-size:15px;font-weight:700;box-shadow:0 4px 14px rgba(231,76,60,.35);transition:all .2s}
  .merge-go-btn:hover:not(:disabled){background:#c0392b;box-shadow:0 6px 18px rgba(231,76,60,.45);transform:translateY(-1px)}
  .merge-go-btn:disabled{background:#e5e7eb;color:#aaa;cursor:not-allowed;box-shadow:none;transform:none}
</style>
