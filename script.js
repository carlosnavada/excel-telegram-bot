// ====== CONFIGURACIÓN ======
const TG_PROXY_URL = 'https://telegram-proxy-excel.navarrored.workers.dev';
const TG_BOT_USERNAME = '@mi_panel_excel_bot';
const HOJA_TELEGRAM = 'Telegram_Historial';
const COLUMNAS_TELEGRAM = ['Miniatura','Fecha','Hora','Autor','Canal original','Tipo','Texto','Enlace','file_id foto','file_id vídeo','Procesado'];

// Guarda los updates cargados para poder convertirlos en tarea por índice
let ULTIMOS_UPDATES = [];

let CANALES_MOSTRADOS = []; // ← guarda el nombre del canal tal como lo muestra el panel

// ====== INICIALIZACIÓN ======
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        const claveGuardada = localStorage.getItem('tg_access_key');
        const statusEl = document.getElementById('tg-key-status');
        if (claveGuardada) {
            statusEl.innerText = '✅ Clave cargada desde sesión anterior.';
            statusEl.style.color = '#107c10';
        } else {
            statusEl.innerText = '⚠️ Aún no has guardado la ACCESS_KEY.';
            statusEl.style.color = '#a80000';
        }
    }
});

// ====== HELPERS ======
function getAuthHeaders() {
    const key = localStorage.getItem('tg_access_key') ||
                (document.getElementById('tg-access-key')?.value.trim());
    return { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + key };
}
function formatFecha(ts) {
    return new Date(ts * 1000).toLocaleString('es-ES', {
        day:'2-digit', month:'2-digit', year:'numeric', hour:'2-digit', minute:'2-digit'
    });
}
function soloFecha(ts) { return new Date(ts*1000).toLocaleDateString('es-ES'); }
function soloHora(ts)  { return new Date(ts*1000).toLocaleTimeString('es-ES',{hour:'2-digit',minute:'2-digit'}); }
function escapeHtml(texto) {
    if (!texto) return '';
    return String(texto).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
// Convierte un Blob a base64 (sin el prefijo "data:...;base64,")
function blobToBase64(blob) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onloadend = () => resolve(String(reader.result).split(',')[1]);
        reader.onerror = reject;
        reader.readAsDataURL(blob);
    });
}
// Extrae los datos "limpios" de un update para la fila de Excel
function extraerDatos(msg) {
    const tipo = msg.video ? 'vídeo' : msg.photo ? 'foto' : msg.document ? 'documento' : (msg.text||msg.caption||'').match(/https?:\/\//) ? 'enlace' : 'texto';
    const canal = msg.forward_from_chat 
    ? (msg.forward_from_chat.title || msg.forward_from_chat.username || 'canal') 
    : '';
    const textoRaw = msg.text || msg.caption || '';
    
    // 1. Extraer TODOS los enlaces de msg.entities (incluidos text_link)
    const enlaces = [];
    if (msg.entities && msg.entities.length > 0) {
        msg.entities.forEach(ent => {
            if (ent.type === 'url' || ent.type === 'text_link') {
                const url = ent.type === 'text_link' ? ent.url : textoRaw.substring(ent.offset, ent.offset + ent.length);
                if (!enlaces.includes(url)) enlaces.push(url);
            }
        });
    }
    // 2. Fallback: si no hay entities, buscar URLs en el texto con regex
    if (enlaces.length === 0) {
        const urlsEnTexto = textoRaw.match(/https?:\/\/[^\s]+/g);
        if (urlsEnTexto) urlsEnTexto.forEach(u => { if (!enlaces.includes(u)) enlaces.push(u); });
    }
    
    // 3. Limpiar el texto: quitar las URLs para que no aparezcan duplicadas
    let textoLimpio = textoRaw;
    enlaces.forEach(url => {
        // Quitar la URL del texto (si está escrita)
        textoLimpio = textoLimpio.replace(url, '').replace(/\s{2,}/g, ' ').trim();
    });
    
    const fotoId = (msg.photo && msg.photo.length) ? msg.photo[msg.photo.length-1].file_id : '';
    const videoId = msg.video ? msg.video.file_id : '';
    
    return {
        fecha: soloFecha(msg.date),
        hora: soloHora(msg.date),
        autor: msg.from?.first_name || msg.from?.username || '?',
        canal,
        tipo,
        texto: textoLimpio,  // ← texto SIN los enlaces
        enlace: enlaces.join('\n'),  // ← todos los enlaces, uno por línea
        fotoId,
        videoId
    };
}

// ⬇️ DESCARGAR ARCHIVO A CARPETA DESCARGAS
// ⬇️ DESCARGAR ARCHIVO (con control de tamaño desde Excel)
async function descargarArchivo(fileId, tipo, timestamp, autor, nombreOriginal = null, tamanoBytes = 0) {
    const key = localStorage.getItem('tg_access_key') || document.getElementById('tg-access-key')?.value.trim();
    if (!key) { feedback('⚠️ Primero guarda tu ACCESS_KEY.', false); return; }

    // 🔒 Capa principal: si ya sabemos que es grande, avisamos SIN llamar al Worker
    const LIMITE_MB = 15;
    if (tamanoBytes && tamanoBytes > LIMITE_MB * 1024 * 1024) {
        const mb = (tamanoBytes / 1024 / 1024).toFixed(1);
        feedback(`⚠️ Archivo muy grande (${mb} MB). El plan gratuito de Cloudflare no permite descargarlo. Guárdalo desde Telegram de escritorio.`, false);
        return;
    }

    try {
        const res = await fetch(TG_PROXY_URL + '/download?file_id=' + encodeURIComponent(fileId), {
            method: 'GET',
            headers: { 'Authorization': 'Bearer ' + key }
        });

        // Red de seguridad (por si el Worker sí detectara 413)
        if (res.status === 413) {
            const info = await res.json();
            const mb = ((info.size || 0) / 1024 / 1024).toFixed(1);
            feedback(`⚠️ Archivo muy grande (${mb} MB). Guárdalo desde Telegram de escritorio.`, false);
            return;
        }

        if (!res.ok) throw new Error('Error al descargar: ' + res.status);
        const blob = await res.blob();

        const fecha = new Date(timestamp * 1000);
        const fechaStr = fecha.toISOString().slice(0, 10);
        const horaStr = fecha.toTimeString().slice(0, 5).replace(':', '-');
        const autorLimpio = autor.replace(/[^a-zA-Z0-9]/g, '_');

        let extension = 'bin';
        if (tipo === 'foto') extension = 'jpg';
        else if (tipo === 'video') extension = 'mp4';
        else if (nombreOriginal && nombreOriginal.includes('.')) extension = nombreOriginal.split('.').pop();

        const nombreArchivo = nombreOriginal
            ? `${fechaStr}_${horaStr}_${autorLimpio}_${nombreOriginal}`
            : `${fechaStr}_${horaStr}_${autorLimpio}_${tipo}.${extension}`;

        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = nombreArchivo;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);

        feedback(`✅ ${tipo} descargado: ${nombreArchivo}`, true);
    } catch (e) {
        feedback('❌ Error al descargar: ' + e.message, false);
    }
}

// ====== ACCIONES ======
const acciones = {

    guardarTelegramKey: () => {
        const input = document.getElementById('tg-access-key');
        const key = input.value.trim();
        const statusEl = document.getElementById('tg-key-status');
        if (!key) { feedback('Pega primero la ACCESS_KEY.', false); return; }
        localStorage.setItem('tg_access_key', key);
        input.value = '';
        statusEl.innerText = '✅ Clave guardada en este navegador.';
        statusEl.style.color = '#107c10';
        feedback('ACCESS_KEY guardada correctamente.', true);
    },

    cargarTelegram: async () => {
        const out = document.getElementById('telegram-resultados');
        const key = localStorage.getItem('tg_access_key') || document.getElementById('tg-access-key')?.value.trim();
        if (!key) { out.innerHTML = '<div class="msg-aviso">⚠️ Primero guarda tu ACCESS_KEY arriba.</div>'; return; }
        out.innerHTML = '<div class="msg-cargando">⏳ Conectando con Telegram...</div>';
        try {
            const r = await fetch(TG_PROXY_URL, { method:'POST', headers:getAuthHeaders(), body: JSON.stringify({ method:'getUpdates', params:{ timeout:5, allowed_updates:['message'] } }) });
            const j = await r.json();
            if (!j.ok) { out.innerHTML = '<div class="msg-error">❌ Error API:<br><pre>'+escapeHtml(JSON.stringify(j,null,2))+'</pre></div>'; return; }
            if (!j.result || j.result.length === 0) { out.innerHTML = '<div class="msg-aviso">📭 No hay mensajes nuevos.<br><br>💡 Abre Telegram, busca <b>'+TG_BOT_USERNAME+'</b> y envíale (o reenvíale) un mensaje. Luego pulsa "Cargar mensajes".</div>'; return; }
    
            ULTIMOS_UPDATES = j.result;
            out.innerHTML = '';
            const contador = document.createElement('div');
            contador.className = 'msg-contador';
            contador.innerText = '✅ '+j.result.length+' mensaje(s) recibido(s):';
            out.appendChild(contador);
    
            for (let idx = 0; idx < j.result.length; idx++) {
                const update = j.result[idx];
                const msg = update.message;
                if (!msg) continue;
    
                const card = document.createElement('div');
                card.className = 'msg-card';
    
                const header = document.createElement('div');
                header.className = 'msg-header';
                let autor = msg.from?.first_name || msg.from?.username || '?';
                let subtitulo = '';
                if (msg.forward_from_chat) subtitulo = 'reenviado de <b>'+escapeHtml(msg.forward_from_chat.title || msg.forward_from_chat.username || 'canal')+'</b>';
                else if (msg.forward_from) subtitulo = 'reenviado de <b>'+escapeHtml(msg.forward_from.first_name || msg.forward_from.username || '?')+'</b>';
                header.innerHTML = '<span class="msg-autor">👤 '+escapeHtml(autor)+'</span> '+(subtitulo?'<span class="msg-subtitulo">'+subtitulo+'</span>':'')+' <span class="msg-fecha">['+formatFecha(msg.date)+']</span>';
                card.appendChild(header);

                // Guardar el nombre del canal tal como lo ve el usuario (para Excel)
                let canalLimpio = '';
                if (msg.forward_from_chat) canalLimpio = msg.forward_from_chat.title || msg.forward_from_chat.username || 'canal';
                else if (msg.forward_from) canalLimpio = msg.forward_from.first_name || msg.forward_from.username || 'usuario';
                CANALES_MOSTRADOS[idx] = canalLimpio;
    
                const body = document.createElement('div');
                body.className = 'msg-body';
                const texto = msg.text || msg.caption || '';
                if (texto) {
                    const p = document.createElement('div');
                    p.className = 'msg-texto';
                    p.innerHTML = escapeHtml(texto).replace(/\n/g,'<br>');
                    body.appendChild(p);
                }
    
                // 📷 FOTOS (con lightbox + descarga)
                if (msg.photo && msg.photo.length > 0) {
                    const foto = msg.photo[msg.photo.length - 1];
                    const fileId = foto.file_id;
                    const img = document.createElement('img');
                    img.className = 'msg-foto';
                    img.alt = 'Foto de Telegram';
                    img.style.cursor = 'pointer';
                    img.title = 'Clic para ampliar';
                    try {
                        const imgRes = await fetch(TG_PROXY_URL+'/download?file_id='+encodeURIComponent(fileId), { 
                            method:'GET', 
                            headers:{ 'Authorization':'Bearer '+key } 
                        });
                        if (imgRes.ok) {
                            const blobUrl = URL.createObjectURL(await imgRes.blob());
                            img.src = blobUrl;
                            img.onclick = () => {
                                const lb = document.getElementById('tg-lightbox');
                                const lbi = document.getElementById('tg-lightbox-img');
                                if (lb && lbi) { lbi.src = blobUrl; lb.classList.add('active'); }
                                else window.open(blobUrl, '_blank');
                            };
                        } else img.alt = '⚠️ No se pudo cargar la imagen';
                    } catch (e) { img.alt = '⚠️ Error: '+e.message; }
                    body.appendChild(img);
                    
                    // Botón de descarga
                    const btnDescarga = document.createElement('button');
                    btnDescarga.className = 'btn-descarga';
                    btnDescarga.innerText = '⬇️ Descargar foto';
                    btnDescarga.onclick = () => descargarArchivo(fileId, 'foto', msg.date, autor, null, foto.file_size || 0);
                    body.appendChild(btnDescarga);
                }
    
                // 🎥 VÍDEO (con miniatura + descarga)
                if (msg.video) {
                    const video = msg.video;
                    const duracion = video.duration ? Math.floor(video.duration / 60) + 'm ' + (video.duration % 60) + 's' : '?';
                    const dimensiones = (video.width && video.height) ? video.width + 'x' + video.height : '';
                    const pesoMB = video.file_size ? (video.file_size / 1024 / 1024).toFixed(1) + ' MB' : '?';
                    const videoFileId = video.file_id;
                    // Telegram puede mandar la miniatura como 'thumbnail' (nuevo) o 'thumb' (antiguo)
                    const thumbFileId = video.thumbnail?.file_id || video.thumb?.file_id || null;
                
                    // 1. Miniatura del vídeo (si existe)
                    if (thumbFileId) {
                        const thumb = document.createElement('img');
                        thumb.className = 'msg-foto';
                        thumb.alt = 'Miniatura del vídeo';
                        thumb.style.cursor = 'pointer';
                        thumb.title = 'Clic para ampliar la miniatura';
                        try {
                            const tRes = await fetch(TG_PROXY_URL + '/download?file_id=' + encodeURIComponent(thumbFileId), {
                                method: 'GET',
                                headers: { 'Authorization': 'Bearer ' + key }
                            });
                            if (tRes.ok) {
                                const tUrl = URL.createObjectURL(await tRes.blob());
                                thumb.src = tUrl;
                                thumb.onclick = () => {
                                    const lb = document.getElementById('tg-lightbox');
                                    const lbi = document.getElementById('tg-lightbox-img');
                                    if (lb && lbi) {
                                        lbi.src = tUrl;
                                        lb.classList.add('active');
                                    }
                                };
                            } else {
                                thumb.alt = '⚠️ No se pudo cargar la miniatura';
                            }
                        } catch (e) {
                            thumb.alt = '⚠️ Error miniatura: ' + e.message;
                        }
                        body.appendChild(thumb);
                    }
                
                    // 2. Tarjeta de metadatos del vídeo
                    const div = document.createElement('div');
                    div.className = 'msg-media-info';
                    div.innerHTML =
                        '🎥 <b>Vídeo</b> · ' + duracion + ' · ' + dimensiones + ' · ' + pesoMB +
                        '<br><small>file_id: <code>' + escapeHtml(videoFileId) + '</code></small>' +
                        (thumbFileId ? '' : '<br><small>⚠️ Telegram no envió miniatura para este vídeo.</small>');
                    body.appendChild(div);
                
                    // 3. Botón de descarga del vídeo completo
                    const btnDescarga = document.createElement('button');
                    btnDescarga.className = 'btn-descarga';
                    btnDescarga.innerText = '⬇️ Descargar vídeo';
                    btnDescarga.onclick = () => descargarArchivo(videoFileId, 'video', msg.date, autor, null, video.file_size || 0);
                    body.appendChild(btnDescarga);
                }
    
                // 📎 DOCUMENTO (con descarga)
                if (msg.document) {
                    const div = document.createElement('div');
                    div.className = 'msg-media-info';
                    div.innerHTML = '📎 Documento: <b>'+escapeHtml(msg.document.file_name||'sin nombre')+'</b><br><small>file_id: <code>'+escapeHtml(msg.document.file_id)+'</code></small>';
                    body.appendChild(div);
                    
                    // Botón de descarga
                    const btnDescarga = document.createElement('button');
                    btnDescarga.className = 'btn-descarga';
                    btnDescarga.innerText = '⬇️ Descargar '+(msg.document.file_name||'archivo');
                    btnDescarga.onclick = () => descargarArchivo(msg.document.file_id, 'documento', msg.date, autor, msg.document.file_name, msg.document.file_size || 0);
                    body.appendChild(btnDescarga);
                }
    
                if (msg.entities && msg.entities.length > 0 && texto) {
                    let htmlTexto = '', pos = 0;
                    msg.entities.forEach(ent => {
                        if (ent.type === 'url' || ent.type === 'text_link') {
                            const url = ent.type === 'text_link' ? ent.url : texto.substring(ent.offset, ent.offset+ent.length);
                            htmlTexto += escapeHtml(texto.substring(pos, ent.offset)) + '<a href="'+escapeHtml(url)+'" target="_blank" class="msg-link">🔗 '+escapeHtml(url)+'</a>';
                            pos = ent.offset + ent.length;
                        }
                    });
                    htmlTexto += escapeHtml(texto.substring(pos));
                    const divTexto = body.querySelector('.msg-texto');
                    if (divTexto) divTexto.innerHTML = htmlTexto.replace(/\n/g,'<br>');
                }
    
                card.appendChild(body);
    
                const accionesDiv = document.createElement('div');
                accionesDiv.className = 'msg-acciones';
                const btnTarea = document.createElement('button');
                btnTarea.className = 'btn-tarea';
                btnTarea.innerText = '➕ Convertir en tarea';
                btnTarea.onclick = () => acciones.convertirEnTarea(idx);
                accionesDiv.appendChild(btnTarea);
                card.appendChild(accionesDiv);
    
                out.appendChild(card);
            }
        } catch (e) {
            out.innerHTML = '<div class="msg-error">❌ Error: '+escapeHtml(e.message)+'<br><br><small>'+(e.stack||'')+'</small></div>';
        }
    },

    // ➕ CONVERTIR EN TAREA (escribe en la hoja Telegram_Historial)
    convertirEnTarea: async (idx) => {
        const update = ULTIMOS_UPDATES[idx];
        const msg = update?.message;
        if (!msg) { feedback('No se encontró el mensaje.', false); return; }
        const d = extraerDatos(msg);
        d.canal = CANALES_MOSTRADOS[idx] || d.canal || '';
    
        // Decidir qué imagen incrustar: foto > thumbnail de vídeo
        let imgFileId = '';
        if (msg.photo && msg.photo.length) imgFileId = msg.photo[msg.photo.length - 1].file_id;
        else if (msg.video && (msg.video.thumbnail?.file_id || msg.video.thumb?.file_id))
            imgFileId = msg.video.thumbnail?.file_id || msg.video.thumb?.file_id;
    
        const key = localStorage.getItem('tg_access_key') || document.getElementById('tg-access-key')?.value.trim();
    
        // Descargar y convertir la imagen a base64 (si la hay)
        let base64 = '';
        if (imgFileId && key) {
            try {
                const res = await fetch(TG_PROXY_URL + '/download?file_id=' + encodeURIComponent(imgFileId), {
                    method: 'GET',
                    headers: { 'Authorization': 'Bearer ' + key }
                });
                if (res.ok) base64 = await blobToBase64(await res.blob());
            } catch (e) {
                console.warn('No se pudo preparar la miniatura:', e.message);
            }
        }
    
        try {
            await Excel.run(async (context) => {
                const hojas = context.workbook.worksheets;
                hojas.load('items/name');
                await context.sync();
    
                let hoja = hojas.items.find(h => h.name === HOJA_TELEGRAM);
    
                // Crear hoja + cabeceras si no existe
                if (!hoja) {
                    hoja = hojas.add(HOJA_TELEGRAM);
                    const cab = hoja.getRange('A1:K1');
                    cab.values = [COLUMNAS_TELEGRAM];
                    cab.format.font.bold = true;
                    cab.format.fill.color = '#0078d4';
                    cab.format.font.color = '#ffffff';
                    hoja.getRange("A:A").format.columnWidth = 90; // columna Miniatura ancha
                    await context.sync();
                }
    
                // Fila destino (1-based)
                const usado = hoja.getUsedRange();
                usado.load('rowCount');
                await context.sync();
                const filaExcel = usado.rowCount + 1;
    
                // Escribir datos (la celda A queda vacía: ahí irá la imagen)
                const datosRango = hoja.getRange(`A${filaExcel}:K${filaExcel}`);
                datosRango.values = [[
                    '', d.fecha, d.hora, d.autor, d.canal, d.tipo,
                    d.texto, d.enlace, d.fotoId, d.videoId, ''
                ]];
    
                // Ajustar alto de fila para que quepa la miniatura
                hoja.getRange(`A${filaExcel}`).getRow().format.rowHeight = 110;
                await context.sync();
    
                // Incrustar la imagen encima de la celda A
                if (base64) {
                    try {
                        const celdaA = hoja.getCell(filaExcel - 1, 0);
                        const rect = celdaA.getBoundingRect();
                        rect.load(['left', 'top', 'width', 'height']);
                        await context.sync();
    
                        const imagen = hoja.shapes.addImage(
                            base64,
                            rect.left + 2,
                            rect.top + 2,
                            Math.max(20, rect.width - 4),
                            Math.max(20, rect.height - 4)
                        );
                        imagen.name = `tg_${idx}_${Date.now()}`;
                        await context.sync();
                    } catch (eImg) {
                        console.warn('No se pudo incrustar la imagen:', eImg.message);
                    }
                }
    
                feedback(`✅ Tarea añadida a '${HOJA_TELEGRAM}' (fila ${filaExcel})${base64 ? ' + miniatura' : ''}.`, true);
            });
        } catch (e) {
            feedback('❌ Error al convertir: ' + e.message, false);
            console.error('Error convertirEnTarea:', e);
        }
    },
    
    enviarTelegram: async () => {
        const key = localStorage.getItem('tg_access_key') || document.getElementById('tg-access-key')?.value.trim();
        const input = document.getElementById('tg-envio');
        const out = document.getElementById('telegram-resultados');
        const texto = input.value.trim();
        if (!key) { out.innerHTML = '<div class="msg-aviso">⚠️ Primero guarda tu ACCESS_KEY.</div>'; return; }
        if (!texto) { out.innerHTML = '<div class="msg-aviso">⚠️ Escribe un mensaje.</div>'; return; }
        out.innerHTML = '<div class="msg-cargando">⏳ Enviando...</div>';
        try {
            const r1 = await fetch(TG_PROXY_URL, { method:'POST', headers:getAuthHeaders(), body: JSON.stringify({ method:'getUpdates', params:{} }) });
            const j1 = await r1.json();
            let chatId = null;
            if (j1.ok && j1.result && j1.result.length>0) chatId = j1.result[j1.result.length-1].message?.chat?.id;
            if (!chatId) { out.innerHTML = `<div class="msg-aviso">⚠️ No hay chat activo.<br><br>💡 Abre Telegram, busca <b>${TG_BOT_USERNAME}</b> y envíale un mensaje primero.</div>`; return; }
            const r2 = await fetch(TG_PROXY_URL, { method:'POST', headers:getAuthHeaders(), body: JSON.stringify({ method:'sendMessage', params:{ chat_id: chatId, text: texto } }) });
            const j2 = await r2.json();
            if (j2.ok) { out.innerHTML = `<div class="msg-ok">✅ Mensaje enviado al chat ${chatId}:\n"${escapeHtml(texto)}"</div>`; input.value=''; }
            else out.innerHTML = `<div class="msg-error">❌ Error al enviar:<br><pre>${escapeHtml(JSON.stringify(j2,null,2))}</pre></div>`;
        } catch (e) { out.innerHTML = `<div class="msg-error">❌ Error: ${escapeHtml(e.message)}</div>`; }
    },

    limpiarTelegram: () => {
        document.getElementById('telegram-resultados').innerHTML = '<div class="msg-aviso">⏳ Sin datos aún. Pulsa "Cargar mensajes".</div>';
        document.getElementById('tg-envio').value = '';
        ULTIMOS_UPDATES = [];
    }
};

// ====== UTILIDAD ======
function feedback(msg, ok) {
    const s = document.getElementById('estado');
    s.innerText = (ok ? '✅ ' : '❌ ') + msg;
    s.style.color = ok ? '#107c10' : '#a80000';
    setTimeout(() => { s.innerText = ''; }, 5000);
}
