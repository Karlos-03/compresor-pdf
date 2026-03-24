<script>
  import imageCompression from 'browser-image-compression';
  import { PDFDocument, PageSizes, degrees, rgb, StandardFonts } from 'pdf-lib';

  let mode = 'convert';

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
      }
      downloadPdfBytes(await pdfDoc.save(), 'Documento_Privado.pdf');
      statusMessage = '¡Completado!';
    } catch (e) { console.error(e); statusMessage = 'Error al procesar.'; }
    finally { isProcessing = false; }
  }

  // ── PDF.js loader (una sola vez) ─────────────────────────────
  let pdfjsReady = false;
  async function ensurePdfJs() {
    if (pdfjsReady) return;
    // CORRECCIÓN: Uso de corchetes para window['pdfjsLib']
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
  let editPages        = [];   // { index, rotation, deleted, thumbnail }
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
  let mergeFile        = null;
  let compressQuality  = 'media';
  let dragIndex        = null;

  // Cargar PDF y generar thumbnails reales con PDF.js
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
    // Renderizar miniaturas en background
    renderThumbnails(buf, count);
  }

  async function renderThumbnails(buf, count) {
    try {
      await ensurePdfJs();
      // CORRECCIÓN: Uso de corchetes para window['pdfjsLib']
      const pdfJs = await window['pdfjsLib'].getDocument({ data: buf }).promise;
      for (let i = 0; i < count; i++) {
        const pg       = await pdfJs.getPage(i + 1);
        const vp       = pg.getViewport({ scale: 0.45 });
        const canvas   = document.createElement('canvas');
        canvas.width   = Math.round(vp.width);
        canvas.height  = Math.round(vp.height);
        await pg.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
        const dataUrl  = canvas.toDataURL('image/jpeg', 0.75);
        // Actualización reactiva: solo el thumbnail cambia
        editPages = editPages.map(p => p.index === i ? { ...p, thumbnail: dataUrl } : p);
      }
    } catch (err) {
      console.warn('Thumbnails fallaron:', err);
    }
  }

  function toggleDeleted(idx) {
    editPages = editPages.map(p => p.index === idx ? { ...p, deleted: !p.deleted } : p);
  }
  function rotatePage(idx, deg) {
    editPages = editPages.map(p => p.index === idx ? { ...p, rotation: (p.rotation + deg + 360) % 360 } : p);
  }
  function addTextAnnotation(pageIndex) {
    textAnnotations = [...textAnnotations, { pageIndex, text: newText, x: textPositionX, y: textPositionY, fontSize: textFontSize, colorHex: textColor }];
  }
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
  function hexToRgb(hex) {
    return rgb(parseInt(hex.slice(1,3),16)/255, parseInt(hex.slice(3,5),16)/255, parseInt(hex.slice(5,7),16)/255);
  }

  async function applyEdits() {
    if (!editPdfDoc) return;
    isEditProcessing = true; editStatus = 'Aplicando cambios…';
    try {
      const srcBytes = await editPdfDoc.save();
      let doc = await PDFDocument.load(srcBytes);

      // Fusionar
      if (activeTool === 'merge' && mergeFile) {
        const mergeBuf = await mergeFile.arrayBuffer();
        const mergeDoc = await PDFDocument.load(mergeBuf, { ignoreEncryption: true });
        const copied   = await doc.copyPages(mergeDoc, mergeDoc.getPageIndices());
        copied.forEach(p => doc.addPage(p));
      }

      // Dividir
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

      // Reordenar + rotar + eliminar
      const newDoc      = await PDFDocument.create();
      const activePages = editPages.filter(p => !p.deleted);
      const copied      = await newDoc.copyPages(doc, activePages.map(p => p.index));
      copied.forEach((cp, i) => {
        if (activePages[i].rotation !== 0) cp.setRotation(degrees(activePages[i].rotation));
        newDoc.addPage(cp);
      });

      // Texto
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

      // Marca de agua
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

      // Comprimir: PDF.js rasteriza, re-embebe como JPEG
      if (activeTool === 'compress') {
        const qMap = { alta: 0.85, media: 0.55, baja: 0.25 };
        const sMap = { alta: 2.0,  media: 1.5,  baja: 1.0  };
        const q = qMap[compressQuality] ?? 0.55;
        const s = sMap[compressQuality] ?? 1.5;
        await ensurePdfJs();
        const curBytes   = await newDoc.save();
        // CORRECCIÓN: Uso de corchetes para window['pdfjsLib']
        const pdfJsDoc   = await window['pdfjsLib'].getDocument({ data: curBytes }).promise;
        const cDoc       = await PDFDocument.create();
        for (let pi = 1; pi <= pdfJsDoc.numPages; pi++) {
          const pg  = await pdfJsDoc.getPage(pi);
          const vp  = pg.getViewport({ scale: s });
          const cv  = document.createElement('canvas');
          cv.width  = Math.round(vp.width); cv.height = Math.round(vp.height);
          await pg.render({ canvasContext: cv.getContext('2d'), viewport: vp }).promise;
          const blob = await new Promise(r => cv.toBlob(r, 'image/jpeg', q));
          const buf  = await blob.arrayBuffer();
          const img  = await cDoc.embedJpg(buf);
          const p    = cDoc.addPage([vp.width, vp.height]);
          p.drawImage(img, { x:0, y:0, width: vp.width, height: vp.height });
        }
        downloadPdfBytes(await cDoc.save(), `${editFileName.replace('.pdf','')}_comprimido.pdf`);
        editStatus = '¡PDF comprimido!'; isEditProcessing = false; return;
      }

      // Contraseña (AES-256 via Web Crypto → .pdfe)
      let finalBytes = await newDoc.save();
      if (activeTool === 'password' && pdfPassword) {
        try {
          const enc = new TextEncoder();
          const km  = await crypto.subtle.importKey('raw', enc.encode(pdfPassword.padEnd(32).slice(0,32)), { name:'AES-CBC' }, false, ['encrypt']);
          const iv  = crypto.getRandomValues(new Uint8Array(16));
          // CORRECCIÓN: finalBytes envuelto en new Uint8Array() para que el editor no marque error
          const encrypted = await crypto.subtle.encrypt({ name:'AES-CBC', iv }, km, new Uint8Array(finalBytes));
          const out = new Uint8Array(4+16+encrypted.byteLength);
          out.set([0x50,0x44,0x46,0x45],0); out.set(iv,4); out.set(new Uint8Array(encrypted),20);
          downloadPdfBytes(out, `${editFileName.replace('.pdf','')}_protegido.pdfe`);
          editStatus = 'PDF cifrado AES-256 (.pdfe) exportado.'; isEditProcessing = false; return;
        } catch { editStatus = '⚠️ Cifrado no disponible.'; }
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
</style>