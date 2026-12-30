// ====== CONFIGURACIÓN ======
const TG_PROXY_URL = 'https://telegram-proxy-excel.navarrored.workers.dev';
const TG_BOT_USERNAME = '@mi_panel_excel_bot';
const HOJA_TELEGRAM = 'Telegram_Historial';
const COLUMNAS_TELEGRAM = ['Fecha','Hora','Autor','Canal original','Tipo','Texto','Enlace','file_id foto','file_id vídeo','Procesado'];

// Guarda los updates cargados para poder convertirlos en tarea por índice
let ULTIMOS_UPDATES = [];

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
// Extrae los datos "limpios" de un update para la fila de Excel
function extraerDatos(msg) {
    const tipo = msg.video ? 'vídeo' : msg.photo ? 'foto' : msg.document ? 'documento' : (msg.text||msg.caption||'').match(/https?:\/\//) ? 'enlace' : 'texto';
    const canal = msg.forward_from_chat ? (msg.forward_from_chat.title || msg.forward_from_chat.username || '') : '';
    const texto = msg.text || msg.caption || '';
    // primer enlace que aparezca en el texto
    const mUrl = texto.match(/https?:\/\/[^\s]+/);
    const enlace = mUrl ? mUrl[0] : '';
    const fotoId = (msg.photo && msg.photo.length) ? msg.photo[msg.photo.length-1].file_id : '';
    const videoId = msg.video ? msg.video.file_id : '';
    return {
        fecha: soloFecha(msg.date),
        hora: soloHora(msg.date),
        autor: msg.from?.first_name || msg.from?.username || '?',
        canal,
        tipo,
        texto,
        enlace,
        fotoId,
        videoId
    };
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
            const r = await fetch(TG_PROXY_URL, {
                method: 'POST',
                headers: getAuthHeaders(),
                body: JSON.stringify({ method: 'getUpdates', params: { timeout: 5, allowed_updates: ['message'] } })
            });
            const j = await r.json();

            if (!j.ok) { out.innerHTML = `<div class="msg-error">❌ Error API:<br><pre>${escapeHtml(JSON.stringify(j,null,2))}</pre></div>`; return; }
            if (!j.result || j.result.length === 0) {
                out.innerHTML = `<div class="msg-aviso">📭 No hay mensajes nuevos.<br><br>💡 Abre Telegram, busca <b>${TG_BOT_USERNAME}</b> y envíale (o reenvíale) un mensaje. Luego pulsa "Cargar mensajes".</div>`;
                return;
            }

            ULTIMOS_UPDATES = j.result;   // ← los guardamos para convertirlos luego
            out.innerHTML = '';
            const contador = document.createElement('div');
            contador.className = 'msg-contador';
            contador.innerText = `✅ ${j.result.length} mensaje(s) recibido(s):`;
            out.appendChild(contador);

            j.result.forEach((update, idx) => {
                const msg = update.message;
                if (!msg) return;

                const card = document.createElement('div');
                card.className = 'msg-card';

                // Cabecera
                const header = document.createElement('div');
                header.className = 'msg-header';
                let autor = msg.from?.first_name || msg.from?.username || '?';
                let subtitulo = '';
                if (msg.forward_from_chat) subtitulo = `reenviado de <b>${escapeHtml(msg.forward_from_chat.title || msg.forward_from_chat.username || 'canal')}</b>`;
                else if (msg.forward_from) subtitulo = `reenviado de <b>${escapeHtml(msg.forward_from.first_name || msg.forward_from.username || '?')}</b>`;
                header.innerHTML = `<span class="msg-autor">👤 ${escapeHtml(autor)}</span> ${subtitulo ? '<span class="msg-subtitulo">'+subtitulo+'</span>' : ''} <span class="msg-fecha">[${formatFecha(msg.date)}]</span>`;
                card.appendChild(header);

                // Cuerpo
                const body = document.createElement('div');
                body.className = 'msg-body';
                const texto = msg.text || msg.caption || '';
                if (texto) {
                    const p = document.createElement('div');
                    p.className = 'msg-texto';
                    p.innerHTML = escapeHtml(texto).replace(/\n/g,'<br>');
                    body.appendChild(p);
                }

                // 📷 FOTOS (con lightbox)
                if (msg.photo && msg.photo.length > 0) {
                    const foto = msg.photo[msg.photo.length - 1];
                    const img = document.createElement('img');
                    img.className = 'msg-foto';
                    img.alt = 'Foto de Telegram';
                    img.style.cursor = 'pointer';
                    img.title = 'Clic para ampliar';
                    try {
                        const imgRes = await fetch(`${TG_PROXY_URL}/download?file_id=${encodeURIComponent(foto.file_id)}`, {
                            method: 'GET', headers: { 'Authorization': 'Bearer ' + key }
                        });
                        if (imgRes.ok) {
                            const blobUrl = URL.createObjectURL(await imgRes.blob());
                            img.src = blobUrl;
                            img.onclick = () => {
                                document.getElementById('tg-lightbox-img').src = blobUrl;
                                document.getElementById('tg-lightbox').classList.add('active');
                            };
                        } else img.alt = '⚠️ No se pudo cargar la imagen';
                    } catch (e) { img.alt = '⚠️ Error: ' + e.message; }
                    body.appendChild(img);
                }

                // 🎥 VÍDEO
                if (msg.video) {
                    const div = document.createElement('div');
                    div.className = 'msg-media-info';
                    div.innerHTML = `🎥 Vídeo (${msg.video.duration}s)<br><small>file_id: <code>${escapeHtml(msg.video.file_id)}</code></small>`;
                    body.appendChild(div);
                }

                // 📎 DOCUMENTO
                if (msg.document) {
                    const div = document.createElement('div');
                    div.className = 'msg-media-info';
                    div.innerHTML = `📎 Documento: <b>${escapeHtml(msg.document.file_name||'sin nombre')}</b><br><small>file_id: <code>${escapeHtml(msg.document.file_id)}</code></small>`;
                    body.appendChild(div);
                }

                // 🔗 Enlaces clicables SIN duplicar (reconstruye el texto con <a>)
                if (msg.entities && msg.entities.length > 0 && texto) {
                    let htmlTexto = '', pos = 0;
                    msg.entities.forEach(ent => {
                        if (ent.type === 'url' || ent.type === 'text_link') {
                            const url = ent.type === 'text_link' ? ent.url : texto.substring(ent.offset, ent.offset+ent.length);
                            htmlTexto += escapeHtml(texto.substring(pos, ent.offset)) +
                                         `<a href="${escapeHtml(url)}" target="_blank" class="msg-link">🔗 ${escapeHtml(url)}</a>`;
                            pos = ent.offset + ent.length;
                        }
                    });
                    htmlTexto += escapeHtml(texto.substring(pos));
                    const divTexto = body.querySelector('.msg-texto');
                    if (divTexto) divTexto.innerHTML = htmlTexto.replace(/\n/g,'<br>');
                }

                card.appendChild(body);

                // ➕ Botón "Convertir en tarea"
                const accionesDiv = document.createElement('div');
                accionesDiv.className = 'msg-acciones';
                const btnTarea = document.createElement('button');
                btnTarea.className = 'btn-tarea';
                btnTarea.innerText = '➕ Convertir en tarea';
                btnTarea.onclick = () => acciones.convertirEnTarea(idx);
                accionesDiv.appendChild(btnTarea);
                card.appendChild(accionesDiv);

                out.appendChild(card);
            });

        } catch (e) {
            out.innerHTML = `<div class="msg-error">❌ Error de red: ${escapeHtml(e.message)}<br><br>Revisa tu VPN/Internet.</div>`;
        }
    },

    // ➕ CONVERTIR EN TAREA (escribe en la hoja Telegram_Historial)
    convertirEnTarea: async (idx) => {
        const update = ULTIMOS_UPDATES[idx];
        const msg = update?.message;
        if (!msg) { feedback('No se encontró el mensaje.', false); return; }
        const d = extraerDatos(msg);

        try {
            await Excel.run(async (context) => {
                const hojas = context.workbook.worksheets;
                hojas.load('items/name');
                await context.sync();

                let hoja = hojas.items.find(h => h.name === HOJA_TELEGRAM);

                // Crear la hoja si no existe, con cabeceras
                if (!hoja) {
                    hoja = hojas.add(HOJA_TELEGRAM);
                    hoja.load('position');
                    await context.sync();
                    const cab = hoja.getCell(0,0).getResizedRange(0, COLUMNAS_TELEGRAM.length-1);
                    cab.values = [COLUMNAS_TELEGRAM];
                    cab.format.font.bold = true;
                    cab.format.fill.color = '#0078d4';
                    cab.format.font.color = '#ffffff';
                    hoja.getColumns().load('items');
                    await context.sync();
                    // autoajustar ancho
                    for (let i=0;i<COLUMNAS_TELEGRAM.length;i++) hoja.getColumn(i).format.columnWidth = 16;
                    await context.sync();
                }

                // Calcular la siguiente fila vacía
                const usado = hoja.getUsedRange();
                usado.load('rowCount');
                await context.sync();
                const fila = usado.rowCount; // 0-based: si hay 1 fila (cabecera), fila=1

                // Escribir la fila
                const celda = hoja.getCell(fila, 0);
                celda.getResizedRange(0, COLUMNAS_TELEGRAM.length-1).values = [[
                    d.fecha, d.hora, d.autor, d.canal, d.tipo, d.texto, d.enlace, d.fotoId, d.videoId, ''
                ]];
                await context.sync();

                feedback(`✅ Tarea añadida a '${HOJA_TELEGRAM}' (fila ${fila+1}).`, true);
            });
        } catch (e) {
            feedback('❌ Error al convertir: ' + e.message, false);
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
