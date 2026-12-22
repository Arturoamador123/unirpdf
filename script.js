document.addEventListener('DOMContentLoaded', () => {
    // --- URL del backend ---
    // 1) Si config.js define window.API_BASE_URL, se usa esa (backend en otro servidor).
    // 2) Si abres index.html desde tu PC (file://) o localhost:5500 etc., usa http://localhost:8001.
    // 3) Si la web está publicada y sirve el backend (mismo dominio), usa rutas relativas.
    const isLocalHost = (location.hostname === 'localhost' || location.hostname === '127.0.0.1') && location.protocol !== 'file:';
    const API_BASE = isLocalHost
        ? ''
        : ((typeof window.API_BASE_URL === 'string' && window.API_BASE_URL.trim() !== '')
            ? window.API_BASE_URL.trim().replace(/\/+$/, '')
            : (location.protocol === 'file:' ? 'http://localhost:8001' : ''));
    const EXTENSION_ID = (typeof window.EXTENSION_ID === 'string') ? window.EXTENSION_ID.trim() : '';

    function fileToBase64(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = () => {
                const res = String(reader.result || '');
                const idx = res.indexOf(',');
                resolve(idx !== -1 ? res.slice(idx + 1) : res);
            };
            reader.onerror = () => reject(new Error('No se pudo leer el archivo.'));
            reader.readAsDataURL(file);
        });
    }

    function base64ToBlob(b64, mimeType) {
        const binStr = atob(b64);
        const len = binStr.length;
        const bytes = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
            bytes[i] = binStr.charCodeAt(i);
        }
        return new Blob([bytes], { type: mimeType || 'application/octet-stream' });
    }

    function sendToExtension(payload, timeoutMs = 90000) {
        return new Promise((resolve) => {
            if (!EXTENSION_ID) {
                resolve({ _noExtReason: 'EXTENSION_ID no configurado' });
                return;
            }
            if (typeof chrome === 'undefined' || !chrome.runtime || !chrome.runtime.sendMessage) {
                resolve({ _noExtReason: 'El navegador o externally_connectable no expuso chrome.runtime en esta URL' });
                return;
            }
            let done = false;
            const timer = setTimeout(() => {
                if (!done) {
                    done = true;
                    resolve({ _noExtReason: 'Tiempo de espera agotado esperando respuesta de la extensión' });
                }
            }, timeoutMs);
            try {
                chrome.runtime.sendMessage(EXTENSION_ID, payload, (response) => {
                    if (done) return;
                    done = true;
                    clearTimeout(timer);
                    if (chrome.runtime.lastError) {
                        resolve({ _noExtReason: chrome.runtime.lastError.message || 'Extensión no responde' });
                    } else {
                        resolve(response || { _noExtReason: 'La extensión respondió vacío' });
                    }
                });
            } catch (err) {
                if (!done) {
                    done = true;
                    clearTimeout(timer);
                    resolve({ _noExtReason: err.message || 'Error al llamar a la extensión' });
                }
            }
        });
    }

    async function isExtensionAvailable() {
        const res = await sendToExtension({ action: 'ping' }, 3500);
        return Boolean(res && res.ok);
    }

    async function refreshEngineStatus() {
        const statusEl = document.getElementById('converter-engine-status');
        if (!statusEl) return;
        if (isLocalHost) {
            statusEl.textContent = 'Motor: Servidor local (RapidOCR)';
            statusEl.classList.add('connected');
            return;
        }
        const res = await sendToExtension({ action: 'ping' }, 3500);
        if (res && res.ok) {
            statusEl.textContent = 'Motor: Extensión local conectada (sin ventana)';
            statusEl.classList.add('connected');
        } else {
            const reason = (res && res._noExtReason) ? res._noExtReason : 'No detectada';
            statusEl.textContent = `Motor: Nube Render (Extensión no conectada: ${reason})`;
            statusEl.classList.remove('connected');
        }
    }

    // --- Navigation Logic ---
    const navHome = document.getElementById('nav-home');
    const navUnifier = document.getElementById('nav-unifier');
    const navSplitter = document.getElementById('nav-splitter');
    const navEditor = document.getElementById('nav-editor');
    const navConverter = document.getElementById('nav-converter');
    
    const homeView = document.getElementById('home-view');
    const unifierView = document.getElementById('unifier-view');
    const splitterView = document.getElementById('splitter-view');
    const editorView = document.getElementById('editor-view');
    const converterView = document.getElementById('converter-view');

    // Cards
    const cardUnifier = document.getElementById('card-unifier');
    const cardSplitter = document.getElementById('card-splitter');
    const cardEditor = document.getElementById('card-editor');
    const cardConverter = document.getElementById('card-converter');

    function hideAllViews() {
        homeView.style.display = 'none';
        unifierView.style.display = 'none';
        if (splitterView) splitterView.style.display = 'none';
        editorView.style.display = 'none';
        converterView.style.display = 'none';
        
        if(navHome) navHome.classList.remove('active');
        navUnifier.classList.remove('active');
        if (navSplitter) navSplitter.classList.remove('active');
        navEditor.classList.remove('active');
        navConverter.classList.remove('active');
    }

    if(navHome) {
        navHome.addEventListener('click', () => {
            hideAllViews();
            navHome.classList.add('active');
            homeView.style.display = 'block';
        });
    }

    function showUnifier() {
        hideAllViews();
        navUnifier.classList.add('active');
        unifierView.style.display = 'block';
    }
    
    function showEditor() {
        hideAllViews();
        navEditor.classList.add('active');
        editorView.style.display = 'block';
    }

    function showConverter() {
        hideAllViews();
        navConverter.classList.add('active');
        converterView.style.display = 'block';
        refreshEngineStatus();
        if (API_BASE) fetch(API_BASE + '/health').catch(() => {});
    }

    function showSplitter() {
        hideAllViews();
        if (navSplitter) navSplitter.classList.add('active');
        if (splitterView) splitterView.style.display = 'block';
        if (API_BASE) fetch(API_BASE + '/health').catch(() => {});
    }

    navUnifier.addEventListener('click', showUnifier);
    if (navSplitter) navSplitter.addEventListener('click', showSplitter);
    navEditor.addEventListener('click', showEditor);
    navConverter.addEventListener('click', showConverter);

    if(cardUnifier) cardUnifier.addEventListener('click', showUnifier);
    if(cardSplitter) cardSplitter.addEventListener('click', showSplitter);
    if(cardEditor) cardEditor.addEventListener('click', showEditor);
    if(cardConverter) cardConverter.addEventListener('click', showConverter);

    // --- Unificador Logic ---
    const folderInput = document.getElementById('folder-input');
    const uploadSection = document.querySelector('#unifier-view .upload-section');
    const filesSection = document.getElementById('files-section');
    const loadingSection = document.getElementById('loading-section');
    const successSection = document.getElementById('success-section');
    const fileList = document.getElementById('file-list');
    const fileCount = document.getElementById('file-count');
    const mergeBtn = document.getElementById('merge-btn');
    const resetBtn = document.getElementById('reset-btn');

    let pdfFiles = [];

    folderInput.addEventListener('change', (event) => {
        const files = Array.from(event.target.files);
        pdfFiles = files.filter(file => file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf'));

        if (pdfFiles.length === 0) {
            alert('No se encontraron archivos PDF en la carpeta seleccionada.');
            return;
        }

        pdfFiles.sort((a, b) => a.lastModified - b.lastModified);
        renderFileList();
        
        uploadSection.style.display = 'none';
        filesSection.style.display = 'block';
    });

    function renderFileList() {
        fileCount.textContent = pdfFiles.length;
        fileList.innerHTML = '';
        pdfFiles.forEach((file, index) => {
            const date = new Date(file.lastModified).toLocaleString();
            const li = document.createElement('li');
            li.className = 'file-item';
            li.innerHTML = `
                <div class="file-info">
                    <span class="file-name" title="${file.name}">${file.name}</span>
                    <span class="file-date">${date}</span>
                </div>
                <div class="file-index">${index + 1}</div>
            `;
            fileList.appendChild(li);
        });
    }

    mergeBtn.addEventListener('click', async () => {
        filesSection.style.display = 'none';
        loadingSection.style.display = 'block';

        try {
            await mergePdfs(pdfFiles);
            loadingSection.style.display = 'none';
            successSection.style.display = 'block';
        } catch (error) {
            console.error(error);
            alert('Ocurrió un error al unir los PDFs. Por favor, revisa la consola para más detalles.');
            loadingSection.style.display = 'none';
            filesSection.style.display = 'block';
        }
    });

    async function mergePdfs(files) {
        const mergedPdf = await PDFLib.PDFDocument.create();
        for (const file of files) {
            const arrayBuffer = await file.arrayBuffer();
            const pdfDoc = await PDFLib.PDFDocument.load(arrayBuffer);
            const copiedPages = await mergedPdf.copyPages(pdfDoc, pdfDoc.getPageIndices());
            copiedPages.forEach((page) => {
                mergedPdf.addPage(page);
            });
        }
        const mergedPdfBytes = await mergedPdf.save();
        downloadBlob(mergedPdfBytes, 'PdfGenerado.pdf', 'application/pdf');
    }

    function downloadBlob(bytes, filename, mimeType) {
        const blob = new Blob([bytes], { type: mimeType });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        setTimeout(() => {
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }, 100);
    }

    resetBtn.addEventListener('click', () => {
        pdfFiles = [];
        folderInput.value = ''; 
        successSection.style.display = 'none';
        uploadSection.style.display = 'block';
    });

    // --- Editor de PDF Avanzado Logic ---
    const editorFileInput = document.getElementById('editor-file-input');
    const editorUploadSection = document.getElementById('editor-upload-section');
    const pdfViewerContainer = document.getElementById('pdf-viewer-container');
    const editorTools = document.getElementById('editor-tools');
    const pdfRenderCanvas = document.getElementById('pdf-render');
    const interactionLayer = document.getElementById('interaction-layer');
    const ctx = pdfRenderCanvas.getContext('2d');
    const appContainer = document.getElementById('app-container');
    
    // Tools
    const toolText = document.getElementById('tool-text');
    const toolImage = document.getElementById('tool-image');
    const toolWatermark = document.getElementById('tool-watermark');
    const toolFullscreen = document.getElementById('tool-fullscreen');
    const savePdfBtn = document.getElementById('save-pdf-btn');
    const pageNumDisplay = document.getElementById('page-num');
    const pageCountDisplay = document.getElementById('page-count');
    const prevPageBtn = document.getElementById('prev-page');
    const nextPageBtn = document.getElementById('next-page');

    // Floating Toolbar
    const floatingToolbar = document.getElementById('floating-toolbar');
    const ftFont = document.getElementById('ft-font');
    const ftBold = document.getElementById('ft-bold');
    const ftSizeDown = document.getElementById('ft-size-down');
    const ftSizeUp = document.getElementById('ft-size-up');
    const ftColor = document.getElementById('ft-color');
    const ftConfirm = document.getElementById('ft-confirm');
    const ftDelete = document.getElementById('ft-delete');

    let pdfDoc = null;
    let pageNum = 1;
    let originalPdfFile = null;
    let activeTool = null;
    let pendingActions = []; // Para cosas como marcas de agua
    let activeTextBox = null;

    editorFileInput.addEventListener('change', (event) => {
        const file = event.target.files[0];
        if (file) {
            originalPdfFile = file;
            editorUploadSection.style.display = 'none';
            pdfViewerContainer.style.display = 'flex';
            editorTools.style.display = 'flex';
            
            // Limpiar overlays anteriores si los hay
            interactionLayer.querySelectorAll('.pdf-overlay-box, .pdf-overlay-image').forEach(el => el.remove());
            
            const fileReader = new FileReader();
            fileReader.onload = function(e) {
                const typedarray = new Uint8Array(e.target.result);
                pdfjsLib.getDocument(typedarray).promise.then(pdf => {
                    pdfDoc = pdf;
                    pageCountDisplay.textContent = pdf.numPages;
                    renderPage(pageNum);
                }).catch(err => {
                    console.error("Error al cargar el PDF: ", err);
                    alert("No se pudo cargar el PDF.");
                });
            };
            fileReader.readAsArrayBuffer(file);
        }
    });

    let currentPageTextItems = [];

    function renderPage(num) {
        pdfDoc.getPage(num).then(page => {
            const scale = appContainer.classList.contains('fullscreen-active') ? 2.0 : 1.5;
            const viewport = page.getViewport({ scale: scale });
            pdfRenderCanvas.height = viewport.height;
            pdfRenderCanvas.width = viewport.width;
            
            interactionLayer.style.width = viewport.width + 'px';
            interactionLayer.style.height = viewport.height + 'px';

            const renderContext = {
                canvasContext: ctx,
                viewport: viewport
            };
            
            page.render(renderContext).promise.then(() => {
                pageNumDisplay.textContent = num;
                updateFloatingToolbarPosition();
            });

            // Extract text items & font metadata for automatic style detection
            currentPageTextItems = [];
            page.getTextContent().then(textContent => {
                const styles = textContent.styles || {};
                currentPageTextItems = (textContent.items || [])
                    .filter(item => item.str && item.str.trim() !== '')
                    .map(item => {
                        const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
                        const fontSize = Math.hypot(tx[2], tx[3]) || (12 * scale);
                        const styleInfo = styles[item.fontName] || {};
                        let realFontName = styleInfo.fontFamily || item.fontName || '';
                        try {
                            if (page.commonObjs && page.commonObjs.has(item.fontName)) {
                                const fontObj = page.commonObjs.get(item.fontName);
                                if (fontObj && fontObj.name) realFontName += ' ' + fontObj.name;
                            }
                        } catch (_) {}
                        const w = (item.width || 0) * scale;
                        const h = fontSize;
                        return {
                            x: tx[4],
                            y: tx[5] - h,
                            w: Math.max(w, 8),
                            h: h,
                            fontSize: fontSize,
                            fontInfo: realFontName.toLowerCase(),
                        };
                    });
            }).catch(() => {
                currentPageTextItems = [];
            });
        });
    }

    prevPageBtn.addEventListener('click', () => {
        if (pageNum <= 1) return;
        pageNum--;
        interactionLayer.querySelectorAll('.pdf-overlay-box, .pdf-overlay-image').forEach(el => {
            el.style.display = parseInt(el.dataset.page) === pageNum ? 'block' : 'none';
        });
        selectTextBox(null);
        renderPage(pageNum);
    });

    nextPageBtn.addEventListener('click', () => {
        if (pageNum >= pdfDoc.numPages) return;
        pageNum++;
        interactionLayer.querySelectorAll('.pdf-overlay-box, .pdf-overlay-image').forEach(el => {
            el.style.display = parseInt(el.dataset.page) === pageNum ? 'block' : 'none';
        });
        selectTextBox(null);
        renderPage(pageNum);
    });

    toolFullscreen.addEventListener('click', () => {
        appContainer.classList.toggle('fullscreen-active');
        if(appContainer.classList.contains('fullscreen-active')) {
            toolFullscreen.textContent = '❌ Salir Pantalla Completa';
            document.body.style.overflow = 'hidden';
        } else {
            toolFullscreen.textContent = '🔲 Pantalla Completa';
            document.body.style.overflow = 'auto';
        }
        if(pdfDoc) renderPage(pageNum);
    });

    const tools = [toolText, toolImage, toolWatermark];
    
    function selectTool(toolElement, toolName) {
        tools.forEach(t => t.classList.remove('active'));
        if (activeTool === toolName) {
            activeTool = null;
            interactionLayer.classList.remove('active');
        } else {
            toolElement.classList.add('active');
            activeTool = toolName;
            interactionLayer.classList.add('active');
        }
    }

    toolText.addEventListener('click', () => selectTool(toolText, 'text'));
    
    // Image tool logic
    const imageUploadInput = document.getElementById('image-upload-input');
    toolImage.addEventListener('click', () => {
        imageUploadInput.click();
    });

    imageUploadInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if(!file) return;
        
        const reader = new FileReader();
        reader.onload = function(event) {
            const base64Src = event.target.result;
            // Comprimir imagen antes de agregarla (reduce tamaño de base64)
            const tempImg = new Image();
            tempImg.onload = function() {
                const MAX_W = 1200;
                let w = tempImg.width, h = tempImg.height;
                if (w > MAX_W) { h = Math.round(h * MAX_W / w); w = MAX_W; }
                const compCanvas = document.createElement('canvas');
                compCanvas.width = w;
                compCanvas.height = h;
                compCanvas.getContext('2d').drawImage(tempImg, 0, 0, w, h);
                const compressed = compCanvas.toDataURL('image/jpeg', 0.80);
                addImageOverlay(compressed);
            };
            tempImg.src = base64Src;
        };
        reader.readAsDataURL(file);
        
        imageUploadInput.value = ''; // reset
    });

    // Watermark tool logic
    toolWatermark.addEventListener('click', () => {
        const rect = interactionLayer.getBoundingClientRect();
        const centerX = (rect.width / 2) - 150;
        const centerY = rect.height / 2;
        
        const box = addTextOverlay(centerX, centerY);
        const content = box.querySelector('div[contenteditable]');
        content.innerText = 'CONFIDENCIAL';
        
        box.style.fontSize = '40px';
        box.style.color = '#9ca3af'; // Gris claro
        box.style.fontWeight = 'bold';
    });

    interactionLayer.addEventListener('mousedown', (e) => {
        if (e.target === interactionLayer) {
            selectTextBox(null);
        }

        if (activeTool === 'text' && e.target === interactionLayer) {
            const rect = interactionLayer.getBoundingClientRect();
            const x = e.clientX - rect.left;
            const y = e.clientY - rect.top;
            addTextOverlay(x, y);
            selectTool(toolText, 'text'); 
        }
    });

    function rgbToHex(rgb) {
        if(!rgb) return '#000000';
        if(rgb.startsWith('#')) return rgb;
        const match = rgb.match(/^rgb\((\d+),\s*(\d+),\s*(\d+)\)$/);
        if (!match) return '#000000';
        function hex(x) {
            return ("0" + parseInt(x).toString(16)).slice(-2);
        }
        return "#" + hex(match[1]) + hex(match[2]) + hex(match[3]);
    }

    function selectTextBox(box) {
        if (activeTextBox) activeTextBox.classList.remove('selected');
        activeTextBox = box;
        
        if (box) {
            box.classList.add('selected');
            floatingToolbar.style.display = 'flex';
            updateFloatingToolbarPosition();
            
            ftColor.value = rgbToHex(box.style.color || 'rgb(0,0,0)');
            if(box.style.fontWeight === 'bold') ftBold.style.background = 'rgba(255,255,255,0.3)';
            else ftBold.style.background = 'transparent';
            
            ftFont.value = box.dataset.font || 'helv';
        } else {
            floatingToolbar.style.display = 'none';
        }
    }

    function updateFloatingToolbarPosition() {
        if (!activeTextBox) return;
        const rect = activeTextBox.getBoundingClientRect();
        const containerRect = interactionLayer.getBoundingClientRect();
        
        floatingToolbar.style.left = (rect.left - containerRect.left) + 'px';
        floatingToolbar.style.top = Math.max(0, (rect.top - containerRect.top - 45)) + 'px';
    }

    function sampleInkColor(bx, by, boxW, boxH, tight) {
        try {
            const sx = Math.max(0, Math.round(tight ? bx : bx - 24));
            const sy = Math.max(0, Math.round(tight ? by : by - 14));
            const sw = Math.min(pdfRenderCanvas.width - sx, Math.max(8, Math.round(tight ? boxW : 48)));
            const sh = Math.min(pdfRenderCanvas.height - sy, Math.max(8, Math.round(tight ? boxH : 28)));
            if (sw <= 2 || sh <= 2) return '#000000';

            const data = ctx.getImageData(sx, sy, sw, sh).data;
            let bgR = 255, bgG = 255, bgB = 255;
            let maxLum = -1;
            for (let i = 0; i < data.length; i += 16) {
                const lum = data[i] * 0.299 + data[i + 1] * 0.587 + data[i + 2] * 0.114;
                if (lum > maxLum) {
                    maxLum = lum;
                    bgR = data[i]; bgG = data[i + 1]; bgB = data[i + 2];
                }
            }

            const inkPixels = [];
            for (let i = 0; i < data.length; i += 4) {
                const r = data[i], g = data[i + 1], b = data[i + 2];
                const diff = Math.abs(r - bgR) + Math.abs(g - bgG) + Math.abs(b - bgB);
                if (diff > 65) {
                    inkPixels.push([r, g, b, diff]);
                }
            }
            if (!inkPixels.length) return '#000000';

            inkPixels.sort((a, b) => b[3] - a[3]);
            const core = inkPixels.slice(0, Math.max(1, Math.floor(inkPixels.length * 0.3)));
            const mid = Math.floor(core.length / 2);
            const medR = core.map(p => p[0]).sort((a, b) => a - b)[mid];
            const medG = core.map(p => p[1]).sort((a, b) => a - b)[mid];
            const medB = core.map(p => p[2]).sort((a, b) => a - b)[mid];
            const toHex = n => ('0' + Math.max(0, Math.min(255, n)).toString(16)).slice(-2);
            return '#' + toHex(medR) + toHex(medG) + toHex(medB);
        } catch (_) {
            return '#000000';
        }
    }

    function detectStyleAtPoint(x, y) {
        const result = {
            font: 'helv',
            cssFont: 'Calibri, Arial, Helvetica, sans-serif',
            fontSize: 14,
            color: '#000000',
            isBold: false,
            isItalic: false,
        };

        let nearest = null;
        let bestDist = 140;

        for (const item of currentPageTextItems) {
            const dx = x < item.x ? item.x - x : (x > item.x + item.w ? x - (item.x + item.w) : 0);
            const dy = y < item.y ? item.y - y : (y > item.y + item.h ? y - (item.y + item.h) : 0);
            const dist = Math.hypot(dx, dy);
            if (dist < bestDist) {
                bestDist = dist;
                nearest = item;
            }
        }

        if (nearest) {
            result.fontSize = Math.max(8, Math.min(72, Number(nearest.fontSize.toFixed(1))));
            const fi = nearest.fontInfo;
            if (fi.includes('courier') || fi.includes('mono') || fi.includes('consolas')) {
                result.font = 'cour';
                result.cssFont = '"Courier New", Courier, monospace';
            } else if ((fi.includes('times') || fi.includes('serif') || fi.includes('georgia') || fi.includes('garamond')) && !fi.includes('sans-serif')) {
                result.font = 'ti-ro';
                result.cssFont = '"Times New Roman", Times, serif';
            } else if (fi.includes('calibri')) {
                result.font = 'helv';
                result.cssFont = 'Calibri, "Segoe UI", Arial, sans-serif';
            } else {
                result.font = 'helv';
                result.cssFont = 'Calibri, Arial, Helvetica, sans-serif';
            }
            if (fi.includes('bold') || fi.includes('black') || fi.includes('heavy') || fi.includes('semibold') || fi.includes('-bd')) {
                result.isBold = true;
            }
            if (fi.includes('italic') || fi.includes('oblique')) {
                result.isItalic = true;
            }
            result.color = sampleInkColor(nearest.x + 2, nearest.y + 2, Math.max(8, nearest.w - 4), Math.max(8, nearest.h - 2), true);
        } else {
            result.color = sampleInkColor(x, y, 48, 28, false);
        }

        return result;
    }

    function addTextOverlay(x, y) {
        const detected = detectStyleAtPoint(x, y);
        const boxWrapper = document.createElement('div');
        boxWrapper.className = 'pdf-overlay-box';
        boxWrapper.style.left = x + 'px';
        boxWrapper.style.top = y + 'px';
        boxWrapper.style.fontSize = detected.fontSize + 'px';
        boxWrapper.style.color = detected.color;
        boxWrapper.style.fontWeight = detected.isBold ? 'bold' : 'normal';
        boxWrapper.style.fontStyle = detected.isItalic ? 'italic' : 'normal';
        boxWrapper.style.fontFamily = detected.cssFont;
        boxWrapper.dataset.font = detected.font;
        boxWrapper.dataset.page = pageNum;

        const content = document.createElement('div');
        content.contentEditable = true;
        content.style.outline = 'none';
        content.style.minWidth = '50px';
        content.style.minHeight = '20px';
        content.innerText = 'Nuevo Texto';
        boxWrapper.appendChild(content);

        interactionLayer.appendChild(boxWrapper);
        selectTextBox(boxWrapper);

        setTimeout(() => {
            content.focus();
            document.execCommand('selectAll', false, null);
        }, 10);

        // Drag logic for the entire box
        let isDragging = false;
        let startX, startY, initialLeft, initialTop;

        boxWrapper.addEventListener('mousedown', (e) => {
            // Drag only if clicking on the padding/border, not the text directly
            // or if it's not focused yet
            if (e.target === boxWrapper || document.activeElement !== content) {
                isDragging = true;
                startX = e.clientX;
                startY = e.clientY;
                initialLeft = parseFloat(boxWrapper.style.left || 0);
                initialTop = parseFloat(boxWrapper.style.top || 0);
                selectTextBox(boxWrapper);
                e.preventDefault(); // prevent losing focus unexpectedly
            }
        });

        document.addEventListener('mousemove', (e) => {
            if (!isDragging) return;
            const dx = e.clientX - startX;
            const dy = e.clientY - startY;
            boxWrapper.style.left = (initialLeft + dx) + 'px';
            boxWrapper.style.top = (initialTop + dy) + 'px';
            updateFloatingToolbarPosition();
        });

        document.addEventListener('mouseup', () => {
            isDragging = false;
        });

        content.addEventListener('mousedown', (e) => {
            selectTextBox(boxWrapper);
            e.stopPropagation(); // don't trigger wrapper drag if clicking exactly on text
        });
        
        content.addEventListener('input', () => {
            updateFloatingToolbarPosition();
        });
        
        return boxWrapper;
    }

    function addImageOverlay(src) {
        const boxWrapper = document.createElement('div');
        boxWrapper.className = 'pdf-overlay-image';
        boxWrapper.style.left = '50px';
        boxWrapper.style.top = '50px';
        boxWrapper.style.width = '200px';
        boxWrapper.dataset.page = pageNum;

        const img = document.createElement('img');
        img.src = src;
        img.draggable = false; // Prevent native browser drag
        
        img.onload = () => {
            const ratio = img.naturalWidth / img.naturalHeight;
            boxWrapper.style.height = (200 / ratio) + 'px';
        };

        boxWrapper.appendChild(img);
        
        // Toolbar for image
        const toolbar = document.createElement('div');
        toolbar.className = 'image-toolbar';
        
        const confirmImgBtn = document.createElement('button');
        confirmImgBtn.innerText = '✓';
        confirmImgBtn.className = 'ft-confirm-btn';
        confirmImgBtn.title = 'Confirmar y soltar imagen';
        confirmImgBtn.onclick = (e) => {
            e.stopPropagation();
            boxWrapper.style.border = '1px solid transparent';
            toolbar.style.display = 'none';
            resizeHandle.style.display = 'none';
            boxWrapper.classList.add('confirmed');
            setTimeout(() => boxWrapper.classList.remove('confirmed'), 700);
        };

        const delBtn = document.createElement('button');
        delBtn.innerText = 'Eliminar';
        delBtn.style.color = '#EF4444';
        delBtn.onclick = () => boxWrapper.remove();
        
        const bgBtn = document.createElement('button');
        bgBtn.innerText = 'Quitar fondo';
        bgBtn.onclick = () => removeWhiteBackground(img);
        
        toolbar.appendChild(confirmImgBtn);
        toolbar.appendChild(bgBtn);
        toolbar.appendChild(delBtn);
        boxWrapper.appendChild(toolbar);

        // Custom resize handle
        const resizeHandle = document.createElement('div');
        resizeHandle.className = 'image-resize-handle';
        boxWrapper.appendChild(resizeHandle);

        boxWrapper.addEventListener('dblclick', () => {
            boxWrapper.style.border = '1px dashed var(--accent-primary)';
            toolbar.style.display = 'flex';
            resizeHandle.style.display = 'block';
        });

        interactionLayer.appendChild(boxWrapper);
        
        let isDragging = false;
        let isResizing = false;
        let startX, startY, initialLeft, initialTop, initialWidth, initialHeight;

        boxWrapper.addEventListener('mousedown', (e) => {
            if (e.target === toolbar || toolbar.contains(e.target)) return;
            
            if (e.target === resizeHandle) {
                isResizing = true;
            } else {
                isDragging = true;
            }
            
            startX = e.clientX;
            startY = e.clientY;
            initialLeft = parseFloat(boxWrapper.style.left || 0);
            initialTop = parseFloat(boxWrapper.style.top || 0);
            initialWidth = boxWrapper.offsetWidth;
            initialHeight = boxWrapper.offsetHeight;
            e.preventDefault(); 
        });

        document.addEventListener('mousemove', (e) => {
            if (isResizing) {
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;
                boxWrapper.style.width = Math.max(50, initialWidth + dx) + 'px';
                boxWrapper.style.height = Math.max(50, initialHeight + dy) + 'px';
            } else if (isDragging) {
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;
                boxWrapper.style.left = (initialLeft + dx) + 'px';
                boxWrapper.style.top = (initialTop + dy) + 'px';
            }
        });

        document.addEventListener('mouseup', () => {
            isDragging = false;
            isResizing = false;
        });
    }

    function removeWhiteBackground(imgElement) {
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');
        canvas.width = imgElement.naturalWidth;
        canvas.height = imgElement.naturalHeight;
        
        ctx.drawImage(imgElement, 0, 0);
        const imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
        const data = imageData.data;
        
        // Loop through pixels
        for (let i = 0; i < data.length; i += 4) {
            const r = data[i];
            const g = data[i + 1];
            const b = data[i + 2];
            
            // If the pixel is very light (close to white), make it transparent
            if (r > 200 && g > 200 && b > 200) {
                data[i + 3] = 0; // Alpha to 0
            }
        }
        
        ctx.putImageData(imageData, 0, 0);
        imgElement.src = canvas.toDataURL('image/png');
    }

    // Floating Toolbar actions
    ftBold.addEventListener('click', () => {
        if (!activeTextBox) return;
        if (activeTextBox.style.fontWeight === 'bold') {
            activeTextBox.style.fontWeight = 'normal';
            ftBold.style.background = 'transparent';
        } else {
            activeTextBox.style.fontWeight = 'bold';
            ftBold.style.background = 'rgba(255,255,255,0.3)';
        }
    });

    ftSizeUp.addEventListener('click', () => {
        if (!activeTextBox) return;
        let size = parseInt(activeTextBox.style.fontSize) || 14;
        activeTextBox.style.fontSize = (size + 2) + 'px';
        updateFloatingToolbarPosition();
    });

    ftSizeDown.addEventListener('click', () => {
        if (!activeTextBox) return;
        let size = parseInt(activeTextBox.style.fontSize) || 14;
        activeTextBox.style.fontSize = Math.max(8, size - 2) + 'px';
        updateFloatingToolbarPosition();
    });

    ftColor.addEventListener('input', (e) => {
        if (!activeTextBox) return;
        activeTextBox.style.color = e.target.value;
    });

    ftFont.addEventListener('change', (e) => {
        if (!activeTextBox) return;
        const val = e.target.value;
        activeTextBox.dataset.font = val;
        if(val === 'helv') activeTextBox.style.fontFamily = 'Arial, Helvetica, sans-serif';
        if(val === 'ti-ro') activeTextBox.style.fontFamily = '"Times New Roman", Times, serif';
        if(val === 'cour') activeTextBox.style.fontFamily = '"Courier New", Courier, monospace';
    });

    if (ftConfirm) {
        ftConfirm.addEventListener('click', () => {
            if (!activeTextBox) return;
            const confirmedBox = activeTextBox;
            const editable = confirmedBox.querySelector('[contenteditable]');
            if (editable) editable.blur();
            selectTextBox(null);
            confirmedBox.classList.add('confirmed');
            setTimeout(() => confirmedBox.classList.remove('confirmed'), 700);
        });
    }

    ftDelete.addEventListener('click', () => {
        if (!activeTextBox) return;
        activeTextBox.remove();
        selectTextBox(null);
    });

    // Save to Backend
    savePdfBtn.addEventListener('click', async () => {
        if (!originalPdfFile) return;
        
        const scale = appContainer.classList.contains('fullscreen-active') ? 2.0 : 1.5;
        const boxes = interactionLayer.querySelectorAll('.pdf-overlay-box');
        
        const finalActions = [...pendingActions];
        
        boxes.forEach(box => {
            const contentDiv = box.querySelector('div[contenteditable]');
            const text = contentDiv.innerText;
            if (text.trim() === '') return;
            
            const x = parseFloat(box.style.left) / scale;
            const size = (parseFloat(box.style.fontSize) || 14) / scale;
            const y = (parseFloat(box.style.top) / scale) + size; 
            
            const colorHex = rgbToHex(box.style.color);
            const isBold = box.style.fontWeight === 'bold';
            const font = box.dataset.font || 'helv';
            const elementPage = parseInt(box.dataset.page) || pageNum;

            finalActions.push({
                type: 'text',
                page: elementPage,
                text: text,
                x: x,
                y: y,
                size: size,
                color: colorHex,
                bold: isBold,
                font: font
            });
        });

        const images = interactionLayer.querySelectorAll('.pdf-overlay-image');
        images.forEach(box => {
            const img = box.querySelector('img');
            const x = parseFloat(box.style.left) / scale;
            const y = parseFloat(box.style.top) / scale;
            const w = box.offsetWidth / scale;
            const h = box.offsetHeight / scale;
            const elementPage = parseInt(box.dataset.page) || pageNum;

            finalActions.push({
                type: 'image',
                page: elementPage,
                src: img.src,
                x: x,
                y: y,
                width: w,
                height: h
            });
        });

        const formData = new FormData();
        formData.append('file', originalPdfFile);
        formData.append('actions', JSON.stringify(finalActions));

        try {
            savePdfBtn.textContent = 'Guardando...';
            savePdfBtn.disabled = true;

            const response = await fetch(API_BASE + '/api/pdf/edit', {
                method: 'POST',
                body: formData
            });

            if (!response.ok) {
                let errMsg = `Error del servidor (${response.status})`;
                try {
                    const errJson = await response.json();
                    errMsg = errJson.detail || errMsg;
                } catch(_) {}
                throw new Error(errMsg);
            }

            const arrayBuffer = await response.arrayBuffer();
            const blob = new Blob([arrayBuffer], { type: 'application/pdf' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = 'PdfEditado.pdf';
            document.body.appendChild(a);
            a.click();
            setTimeout(() => {
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }, 100);
            
            alert('PDF guardado exitosamente.');
        } catch (error) {
            console.error(error);
            if (error.message && error.message.startsWith('Error del servidor')) {
                alert('Error del servidor: ' + error.message);
            } else {
                alert('Hubo un problema al procesar el PDF. Asegúrate de que el backend esté corriendo.\n\nDetalle: ' + error.message);
            }
        } finally {
            savePdfBtn.textContent = 'Guardar PDF';
            savePdfBtn.disabled = false;
        }
    });

    // --- Convertidor Logic ---
    const converterFileInput = document.getElementById('converter-file-input');
    const converterUploadSection = document.getElementById('converter-upload-section');
    const converterOptions = document.getElementById('converter-options');
    const converterFilename = document.getElementById('converter-filename');
    const convertTarget = document.getElementById('convert-target');
    const convertModeContainer = document.getElementById('convert-mode-container');
    const labelModeAll = document.getElementById('label-mode-all');
    const labelModeTables = document.getElementById('label-mode-tables');
    const labelModeAgregados = document.getElementById('label-mode-agregados');
    const changeConvertFileBtn = document.getElementById('change-convert-file-btn');
    const startConvertBtn = document.getElementById('start-convert-btn');
    const converterLoading = document.getElementById('converter-loading');
    
    let converterFile = null;
    const supportedImages = ['png', 'jpg', 'jpeg', 'webp', 'bmp', 'tiff', 'tif'];

    function updateModeUI() {
        const target = convertTarget ? convertTarget.value : 'xlsx';
        if (labelModeAgregados) {
            labelModeAgregados.style.display = (target === 'xlsx') ? '' : 'none';
            const agrRadio = labelModeAgregados.querySelector('input[type="radio"]');
            if (target !== 'xlsx' && agrRadio && agrRadio.checked) {
                const allRadio = labelModeAll ? labelModeAll.querySelector('input[type="radio"]') : null;
                if (allRadio) allRadio.checked = true;
            }
        }
        const selectedRadio = document.querySelector('input[name="conversion-mode"]:checked');
        const modeVal = selectedRadio ? selectedRadio.value : 'all';
        if (labelModeAll && labelModeTables) {
            labelModeAll.classList.toggle('active', modeVal === 'all');
            labelModeTables.classList.toggle('active', modeVal === 'tables');
        }
        if (labelModeAgregados) {
            labelModeAgregados.classList.toggle('active', modeVal === 'agregados');
        }
        // Mostrar selector de modo cuando la salida sea Excel, Word o PowerPoint
        if (convertModeContainer) {
            const target = convertTarget.value;
            if (target === 'xlsx' || target === 'docx' || target === 'pptx') {
                convertModeContainer.style.display = 'flex';
            } else {
                convertModeContainer.style.display = 'none';
            }
        }
    }

    document.querySelectorAll('input[name="conversion-mode"]').forEach(radio => {
        radio.addEventListener('change', updateModeUI);
    });

    if (convertTarget) {
        convertTarget.addEventListener('change', updateModeUI);
    }

    if (changeConvertFileBtn) {
        changeConvertFileBtn.addEventListener('click', () => {
            converterFile = null;
            converterFileInput.value = '';
            converterOptions.style.display = 'none';
            converterUploadSection.style.display = 'block';
        });
    }

    converterFileInput.addEventListener('change', (event) => {
        const file = event.target.files[0];
        if (file) {
            converterFile = file;
            converterFilename.textContent = file.name;
            
            convertTarget.innerHTML = '';
            const ext = file.name.split('.').pop().toLowerCase();
            
            if (ext === 'pdf') {
                convertTarget.innerHTML = `
                    <option value="xlsx">Excel (.xlsx)</option>
                    <option value="csv">CSV para Excel (.csv)</option>
                    <option value="docx">Word (.docx)</option>
                    <option value="pptx">PowerPoint (.pptx)</option>
                `;
            } else if (supportedImages.includes(ext)) {
                convertTarget.innerHTML = `
                    <option value="xlsx">Excel (.xlsx)</option>
                    <option value="csv">CSV para Excel (.csv)</option>
                    <option value="docx">Word (.docx)</option>
                    <option value="pptx">PowerPoint (.pptx)</option>
                    <option value="pdf">PDF (.pdf)</option>
                `;
            } else if (ext === 'docx' || ext === 'pptx') {
                convertTarget.innerHTML = `
                    <option value="pdf">PDF (.pdf)</option>
                `;
            } else {
                alert('Formato no soportado. Selecciona un archivo PDF, Imagen (PNG, JPG, WEBP, BMP, TIFF), DOCX o PPTX.');
                converterFileInput.value = '';
                return;
            }
            
            updateModeUI();
            converterUploadSection.style.display = 'none';
            converterOptions.style.display = 'block';
        }
    });

    startConvertBtn.addEventListener('click', async () => {
        if (!converterFile) return;
        const targetFormat = convertTarget.value;
        const selectedRadio = document.querySelector('input[name="conversion-mode"]:checked');
        const conversionMode = selectedRadio ? selectedRadio.value : 'all';
        
        converterOptions.style.display = 'none';
        converterLoading.style.display = 'block';
        
        const formData = new FormData();
        formData.append('file', converterFile);
        formData.append('target_format', targetFormat);
        formData.append('conversion_mode', conversionMode);
        
        try {
            const mimeType = targetFormat === 'pdf' ? 'application/pdf' : 
                             targetFormat === 'docx' ? 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' :
                             targetFormat === 'pptx' ? 'application/vnd.openxmlformats-officedocument.presentationml.presentation' :
                             targetFormat === 'csv' ? 'text/csv;charset=utf-8;' :
                             targetFormat === 'xlsx' ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' : '';

            const dotIdx = converterFile.name.lastIndexOf('.');
            const originalName = dotIdx !== -1 ? converterFile.name.substring(0, dotIdx) : converterFile.name;
            const suffix = (conversionMode === 'tables' && targetFormat !== 'pdf') ? 'tablas' : 'convertido';
            let downloadName = `${originalName}_${suffix}.${targetFormat}`;
            let blob = null;

            // If running on web (Vercel) and the user's hidden Chrome/Edge extension is installed, process locally via extension
            if (!isLocalHost && await isExtensionAvailable()) {
                const fileB64 = await fileToBase64(converterFile);
                const extResp = await sendToExtension({
                    action: 'convert_pdf',
                    file_base64: fileB64,
                    filename: converterFile.name,
                    target_format: targetFormat,
                    conversion_mode: conversionMode
                });
                if (extResp && extResp.ok && extResp.file_base64) {
                    blob = base64ToBlob(extResp.file_base64, mimeType);
                    if (extResp.filename) downloadName = extResp.filename;
                } else if (extResp && extResp.error) {
                    throw new Error(extResp.error);
                }
            }

            if (!blob) {
                const response = await fetch(API_BASE + '/api/convert', {
                    method: 'POST',
                    body: formData
                });

                if (!response.ok) {
                    let detail = 'Error en la conversión';
                    try {
                        const err = await response.json();
                        detail = err.detail || detail;
                    } catch (_) {}
                    throw new Error(detail);
                }

                const arrayBuffer = await response.arrayBuffer();
                blob = new Blob([arrayBuffer], { type: mimeType });

                const disp = response.headers.get('Content-Disposition');
                if (disp && conversionMode === 'agregados') {
                    const fnMatch = disp.match(/filename="?([^"]+)"?/i);
                    if (fnMatch && fnMatch[1]) {
                        downloadName = fnMatch[1];
                    }
                }
            }

            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = downloadName;
            
            document.body.appendChild(a);
            a.click();
            setTimeout(() => {
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }, 100);
            
            alert('¡Conversión exitosa!');
            converterLoading.style.display = 'none';
            converterUploadSection.style.display = 'block';
            converterFile = null;
            converterFileInput.value = '';
        } catch (error) {
            console.error(error);
            const msg = (error.message === 'Failed to fetch')
                ? 'El servidor en la nube está despertando o procesando demasiada carga. Espera unos segundos e intenta de nuevo.'
                : error.message;
            alert('Hubo un problema: ' + msg);
            converterLoading.style.display = 'none';
            converterOptions.style.display = 'block';
        }
    });

    // --- Drag and Drop Global Helper ---
    function setupDragAndDrop(dropZoneId, inputId) {
        const dropZone = document.getElementById(dropZoneId);
        const input = document.getElementById(inputId);
        if(!dropZone || !input) return;

        ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
            dropZone.addEventListener(eventName, preventDefaults, false);
        });

        function preventDefaults(e) {
            e.preventDefault();
            e.stopPropagation();
        }

        ['dragenter', 'dragover'].forEach(eventName => {
            dropZone.addEventListener(eventName, () => dropZone.style.background = 'rgba(139, 92, 246, 0.2)', false);
        });

        ['dragleave', 'drop'].forEach(eventName => {
            dropZone.addEventListener(eventName, () => dropZone.style.background = '', false);
        });

        dropZone.addEventListener('drop', (e) => {
            const dt = e.dataTransfer;
            const files = dt.files;
            
            if(files && files.length > 0) {
                input.files = files;
                input.dispatchEvent(new Event('change'));
            }
        }, false);
        
        // Evitar que el navegador abra el archivo si se suelta fuera de la zona
        window.addEventListener('dragover', preventDefaults, false);
        window.addEventListener('drop', preventDefaults, false);
    }

    // --- Separador de PDFs Logic ---
    const splitterFileInput = document.getElementById('splitter-file-input');
    const splitterUploadSection = document.getElementById('splitter-upload-section');
    const splitterOptions = document.getElementById('splitter-options');
    const splitterFilename = document.getElementById('splitter-filename');
    const splitterTotalPagesEl = document.getElementById('splitter-total-pages');
    const labelSplitFixed = document.getElementById('label-split-fixed');
    const labelSplitRanges = document.getElementById('label-split-ranges');
    const splitFixedPanel = document.getElementById('split-fixed-panel');
    const splitRangesPanel = document.getElementById('split-ranges-panel');
    const splitIntervalInput = document.getElementById('split-interval-input');
    const splitterRangesList = document.getElementById('splitter-ranges-list');
    const addRangeBtn = document.getElementById('add-range-btn');
    const splitRangesText = document.getElementById('split-ranges-text');
    const splitterPreview = document.getElementById('splitter-preview');
    const changeSplitFileBtn = document.getElementById('change-split-file-btn');
    const startSplitBtn = document.getElementById('start-split-btn');
    const splitterLoading = document.getElementById('splitter-loading');
    const splitterPreviewCanvas = document.getElementById('splitter-preview-canvas');
    const splitterPrevPageBtn = document.getElementById('splitter-prev-page');
    const splitterNextPageBtn = document.getElementById('splitter-next-page');
    const splitterCurPageEl = document.getElementById('splitter-cur-page');
    const splitterMaxPageEl = document.getElementById('splitter-max-page');
    const splitterPageBadge = document.getElementById('splitter-page-badge');
    const splitterPagePills = document.getElementById('splitter-page-pills');

    let splitterFile = null;
    let splitterPdfDoc = null;
    let splitterTotalPages = 0;
    let splitterCurrentPage = 1;

    function renderSplitterPreviewPage(num) {
        if (!splitterPdfDoc || !splitterPreviewCanvas) return;
        splitterCurrentPage = Math.max(1, Math.min(splitterTotalPages, num));
        if (splitterCurPageEl) splitterCurPageEl.textContent = splitterCurrentPage;
        if (splitterMaxPageEl) splitterMaxPageEl.textContent = splitterTotalPages;

        if (splitterPagePills) {
            splitterPagePills.querySelectorAll('.splitter-pill').forEach((btn, idx) => {
                btn.classList.toggle('active', idx + 1 === splitterCurrentPage);
            });
        }

        splitterPdfDoc.getPage(splitterCurrentPage).then(page => {
            const viewport = page.getViewport({ scale: 1.0 });
            const canvasCtx = splitterPreviewCanvas.getContext('2d');
            splitterPreviewCanvas.width = viewport.width;
            splitterPreviewCanvas.height = viewport.height;
            page.render({ canvasContext: canvasCtx, viewport: viewport });
        });
        updateSplitterPageBadge();
    }

    function updateSplitterPageBadge() {
        if (!splitterPageBadge || !splitterTotalPages) return;
        const mode = getSplitMode();
        let rangesList = [];
        if (mode === 'fixed') {
            const step = Math.max(1, parseInt(splitIntervalInput.value, 10) || 1);
            for (let s = 1; s <= splitterTotalPages; s += step) {
                rangesList.push([s, Math.min(splitterTotalPages, s + step - 1)]);
            }
        } else {
            const res = collectCustomRanges();
            if (!res.error) rangesList = res.ranges;
        }

        const matchIdx = rangesList.findIndex(([s, e]) => splitterCurrentPage >= s && splitterCurrentPage <= e);
        if (matchIdx !== -1) {
            const [s, e] = rangesList[matchIdx];
            splitterPageBadge.textContent = `Archivo ${matchIdx + 1} (${s === e ? 'Pág. ' + s : 'Págs. ' + s + '-' + e})`;
            splitterPageBadge.classList.remove('out-of-range');
        } else {
            splitterPageBadge.textContent = 'Fuera de rango';
            splitterPageBadge.classList.add('out-of-range');
        }
    }

    function buildSplitterPagePills() {
        if (!splitterPagePills) return;
        splitterPagePills.innerHTML = '';
        const limit = Math.min(splitterTotalPages, 100);
        for (let i = 1; i <= limit; i++) {
            const btn = document.createElement('button');
            btn.type = 'button';
            btn.className = 'splitter-pill' + (i === 1 ? ' active' : '');
            btn.textContent = i;
            btn.addEventListener('click', () => renderSplitterPreviewPage(i));
            splitterPagePills.appendChild(btn);
        }
    }

    if (splitterPrevPageBtn) {
        splitterPrevPageBtn.addEventListener('click', () => {
            if (splitterCurrentPage > 1) renderSplitterPreviewPage(splitterCurrentPage - 1);
        });
    }
    if (splitterNextPageBtn) {
        splitterNextPageBtn.addEventListener('click', () => {
            if (splitterCurrentPage < splitterTotalPages) renderSplitterPreviewPage(splitterCurrentPage + 1);
        });
    }

    function getSplitMode() {
        const checked = document.querySelector('input[name="split-mode"]:checked');
        return checked ? checked.value : 'fixed';
    }

    function addRangeRow(startVal = 1, endVal = 1) {
        if (!splitterRangesList) return;
        const row = document.createElement('div');
        row.className = 'range-row';

        const lbl1 = document.createElement('span');
        lbl1.textContent = 'De';
        const inpStart = document.createElement('input');
        inpStart.type = 'number';
        inpStart.className = 'range-input range-start';
        inpStart.min = 1;
        inpStart.max = Math.max(1, splitterTotalPages);
        inpStart.value = startVal;

        const lbl2 = document.createElement('span');
        lbl2.textContent = 'a';
        const inpEnd = document.createElement('input');
        inpEnd.type = 'number';
        inpEnd.className = 'range-input range-end';
        inpEnd.min = 1;
        inpEnd.max = Math.max(1, splitterTotalPages);
        inpEnd.value = endVal;

        const delBtn = document.createElement('button');
        delBtn.type = 'button';
        delBtn.className = 'range-remove-btn';
        delBtn.textContent = 'Quitar';
        delBtn.addEventListener('click', () => {
            row.remove();
            updateSplitterPreview();
        });

        inpStart.addEventListener('input', updateSplitterPreview);
        inpEnd.addEventListener('input', updateSplitterPreview);

        row.append(lbl1, inpStart, lbl2, inpEnd, delBtn);
        splitterRangesList.appendChild(row);
        updateSplitterPreview();
    }

    function collectCustomRanges() {
        const textVal = (splitRangesText ? splitRangesText.value : '').trim();
        if (textVal) {
            const out = [];
            const parts = textVal.split(',').map(s => s.trim()).filter(Boolean);
            for (const part of parts) {
                const m = part.match(/^(\d+)\s*(?:-\s*(\d+))?$/);
                if (!m) return { error: `Rango inválido: "${part}". Usa formato 1-3, 4, 5-8.` };
                const s = parseInt(m[1], 10);
                const e = m[2] ? parseInt(m[2], 10) : s;
                if (s < 1 || e > splitterTotalPages || s > e) {
                    return { error: `Rango fuera de límites (${s}-${e}). Máximo ${splitterTotalPages} páginas.` };
                }
                out.push([s, e]);
            }
            return { ranges: out };
        }
        const rows = splitterRangesList ? splitterRangesList.querySelectorAll('.range-row') : [];
        const out = [];
        for (const r of rows) {
            const s = parseInt(r.querySelector('.range-start').value, 10);
            const e = parseInt(r.querySelector('.range-end').value, 10);
            if (isNaN(s) || isNaN(e) || s < 1 || e > splitterTotalPages || s > e) {
                return { error: `Rango inválido (${s || '?'}-${e || '?'}). El PDF tiene ${splitterTotalPages} páginas.` };
            }
            out.push([s, e]);
        }
        if (!out.length) return { error: 'Agrega al menos un rango de páginas.' };
        return { ranges: out };
    }

    function updateSplitterPreview() {
        if (!splitterPreview || !splitterTotalPages) return;
        const mode = getSplitMode();
        if (labelSplitFixed && labelSplitRanges) {
            labelSplitFixed.classList.toggle('active', mode === 'fixed');
            labelSplitRanges.classList.toggle('active', mode === 'ranges');
        }
        if (splitFixedPanel && splitRangesPanel) {
            splitFixedPanel.style.display = mode === 'fixed' ? 'flex' : 'none';
            splitRangesPanel.style.display = mode === 'ranges' ? 'flex' : 'none';
        }

        if (mode === 'fixed') {
            const step = Math.max(1, parseInt(splitIntervalInput.value, 10) || 1);
            const parts = [];
            for (let s = 1; s <= splitterTotalPages; s += step) {
                const e = Math.min(splitterTotalPages, s + step - 1);
                parts.push(s === e ? `Pág. ${s}` : `Págs. ${s}-${e}`);
            }
            const shown = parts.slice(0, 6).join(' · ') + (parts.length > 6 ? ` ... (+${parts.length - 6} más)` : '');
            splitterPreview.textContent = `Se generarán ${parts.length} archivo(s): ${shown}`;
        } else {
            const res = collectCustomRanges();
            if (res.error) {
                splitterPreview.textContent = res.error;
            } else {
                const summary = res.ranges.map(([s, e]) => (s === e ? `Pág. ${s}` : `Págs. ${s}-${e}`)).join(' · ');
                splitterPreview.textContent = `Se generarán ${res.ranges.length} archivo(s): ${summary}`;
            }
        }
        updateSplitterPageBadge();
    }

    document.querySelectorAll('input[name="split-mode"]').forEach(r => r.addEventListener('change', updateSplitterPreview));
    if (splitIntervalInput) splitIntervalInput.addEventListener('input', updateSplitterPreview);
    if (splitRangesText) splitRangesText.addEventListener('input', updateSplitterPreview);
    if (addRangeBtn) {
        addRangeBtn.addEventListener('click', () => {
            const rows = splitterRangesList.querySelectorAll('.range-row');
            let nextStart = 1;
            if (rows.length > 0) {
                const lastEnd = parseInt(rows[rows.length - 1].querySelector('.range-end').value, 10) || 1;
                nextStart = Math.min(splitterTotalPages, lastEnd + 1);
            }
            addRangeRow(nextStart, splitterTotalPages);
        });
    }

    if (changeSplitFileBtn) {
        changeSplitFileBtn.addEventListener('click', () => {
            splitterFile = null;
            splitterTotalPages = 0;
            splitterFileInput.value = '';
            splitterOptions.style.display = 'none';
            splitterUploadSection.style.display = 'block';
        });
    }

    if (splitterFileInput) {
        splitterFileInput.addEventListener('change', (event) => {
            const file = event.target.files[0];
            if (!file) return;
            if (!file.name.toLowerCase().endsWith('.pdf')) {
                alert('Por favor selecciona un archivo PDF.');
                splitterFileInput.value = '';
                return;
            }
            splitterFile = file;
            splitterFilename.textContent = file.name;

            const reader = new FileReader();
            reader.onload = function() {
                const typedarray = new Uint8Array(this.result);
                pdfjsLib.getDocument(typedarray).promise.then(doc => {
                    splitterPdfDoc = doc;
                    splitterTotalPages = doc.numPages;
                    splitterTotalPagesEl.textContent = splitterTotalPages;
                    if (splitIntervalInput) {
                        splitIntervalInput.max = splitterTotalPages;
                        splitIntervalInput.value = 1;
                    }
                    if (splitterRangesList) {
                        splitterRangesList.innerHTML = '';
                        const mid = Math.max(1, Math.floor(splitterTotalPages / 2));
                        addRangeRow(1, mid);
                        if (splitterTotalPages > 1) addRangeRow(mid + 1, splitterTotalPages);
                    }
                    if (splitRangesText) splitRangesText.value = '';
                    buildSplitterPagePills();
                    renderSplitterPreviewPage(1);
                    updateSplitterPreview();
                    splitterUploadSection.style.display = 'none';
                    splitterOptions.style.display = 'block';
                }).catch(() => {
                    alert('No se pudo leer el PDF seleccionado.');
                });
            };
            reader.readAsArrayBuffer(file);
        });
    }

    if (startSplitBtn) {
        startSplitBtn.addEventListener('click', async () => {
            if (!splitterFile) return;
            const mode = getSplitMode();
            const formData = new FormData();
            formData.append('file', splitterFile);
            formData.append('split_mode', mode);

            if (mode === 'fixed') {
                const step = Math.max(1, parseInt(splitIntervalInput.value, 10) || 1);
                formData.append('interval', String(step));
            } else {
                const res = collectCustomRanges();
                if (res.error) {
                    alert(res.error);
                    return;
                }
                formData.append('ranges_json', JSON.stringify(res.ranges));
            }

            splitterOptions.style.display = 'none';
            splitterLoading.style.display = 'block';

            try {
                let blob = null;
                let dlName = 'pdf_dividido.zip';

                if (!isLocalHost && await isExtensionAvailable()) {
                    const fileB64 = await fileToBase64(splitterFile);
                    const extResp = await sendToExtension({
                        action: 'split_pdf',
                        file_base64: fileB64,
                        filename: splitterFile.name,
                        split_mode: mode,
                        interval: mode === 'fixed' ? (parseInt(splitIntervalInput.value, 10) || 1) : 1,
                        ranges: mode === 'ranges' ? JSON.parse(formData.get('ranges_json') || '[]') : []
                    });
                    if (extResp && extResp.ok && extResp.file_base64) {
                        const extMime = (extResp.filename || '').endsWith('.pdf') ? 'application/pdf' : 'application/zip';
                        blob = base64ToBlob(extResp.file_base64, extMime);
                        if (extResp.filename) dlName = extResp.filename;
                    } else if (extResp && extResp.error) {
                        throw new Error(extResp.error);
                    }
                }

                if (!blob) {
                    const response = await fetch(API_BASE + '/api/split-pdf', {
                        method: 'POST',
                        body: formData,
                    });
                    if (!response.ok) {
                        let detail = 'Error al dividir el PDF';
                        try {
                            const err = await response.json();
                            detail = err.detail || detail;
                        } catch (_) {}
                        throw new Error(detail);
                    }

                    blob = await response.blob();
                    const disp = response.headers.get('Content-Disposition');
                    if (disp) {
                        const m = disp.match(/filename="?([^"]+)"?/i);
                        if (m && m[1]) dlName = m[1];
                    }
                }

                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = dlName;
                document.body.appendChild(a);
                a.click();
                setTimeout(() => {
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                }, 100);

                alert('PDF dividido correctamente.');
                splitterLoading.style.display = 'none';
                splitterUploadSection.style.display = 'block';
                splitterFile = null;
                splitterFileInput.value = '';
            } catch (error) {
                alert('Hubo un problema: ' + error.message);
                splitterLoading.style.display = 'none';
                splitterOptions.style.display = 'block';
            }
        });
    }

    setupDragAndDrop('drop-zone', 'folder-input');
    setupDragAndDrop('splitter-drop-zone', 'splitter-file-input');
    setupDragAndDrop('editor-drop-zone', 'editor-file-input');
    setupDragAndDrop('converter-drop-zone', 'converter-file-input');

});
