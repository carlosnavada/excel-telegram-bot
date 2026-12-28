// ====== CONFIGURACIÓN ======
const TG_PROXY_URL = 'https://telegram-proxy-excel.navarrored.workers.dev';
const TG_BOT_USERNAME = '@mi_panel_excel_bot';

// ====== INICIALIZACIÓN ======
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        // Al arrancar, comprobamos si ya hay clave guardada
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

// ====== ACCIONES ======
const acciones = {

    _getTelegramKey: () => {
        const guardada = localStorage.getItem('tg_access_key');
        const input = document.getElementById('tg-access-key');
        return (input && input.value.trim()) ? input.value.trim() : guardada;
    },

    guardarTelegramKey: () => {
        const input = document.getElementById('tg-access-key');
        const key = input.value.trim();
        const statusEl = document.getElementById('tg-key-status');
        if (!key) {
            feedback('Pega primero la ACCESS_KEY.', false);
            return;
        }
        localStorage.setItem('tg_access_key', key);
        input.value = '';
        statusEl.innerText = '✅ Clave guardada en este navegador.';
        statusEl.style.color = '#107c10';
        feedback('ACCESS_KEY guardada correctamente.', true);
    },

    cargarTelegram: async () => {
        const key = acciones._getTelegramKey();
        const out = document.getElementById('telegram-resultados');
        if (!key) {
            out.innerText = '⚠️ Primero guarda tu ACCESS_KEY arriba.';
            return;
        }
        out.innerText = '⏳ Conectando con Telegram...';
        try {
            const r = await fetch(TG_PROXY_URL, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': 'Bearer ' + key
                },
                body: JSON.stringify({
                    method: 'getUpdates',
                    params: { timeout: 5, allowed_updates: ['message'] }
                })
            });
            const j = await r.json();

            if (!j.ok) {
                out.innerText = '❌ Error API:\n' + JSON.stringify(j, null, 2);
                return;
            }
            if (!j.result || j.result.length === 0) {
                out.innerText = '📭 No hay mensajes nuevos.\n\n💡 Abre Telegram, busca ' + TG_BOT_USERNAME + ' y envíale un mensaje. Luego vuelve a pulsar "Cargar mensajes".';
                return;
            }

            const textos = j.result.map(u => {
                const m = u.message;
                if (!m) return null;
                const de = m.from?.first_name || m.from?.username || '?';
                const texto = m.text || (m.photo ? '📷 [foto]' : '(contenido no texto)');
                const fecha = new Date(m.date * 1000).toLocaleString('es-ES');
                return `👤 ${de}  [${fecha}]\n   ${texto}`;
            }).filter(Boolean).join('\n\n');

            out.innerText = `✅ ${j.result.length} mensaje(s) recibido(s):\n\n${textos}`;
        } catch (e) {
            out.innerText = '❌ Error de red: ' + e.message + '\n\nRevisa tu VPN/Internet.';
        }
    },

    enviarTelegram: async () => {
        const key = acciones._getTelegramKey();
        const input = document.getElementById('tg-envio');
        const out = document.getElementById('telegram-resultados');
        const texto = input.value.trim();
        if (!key) {
            out.innerText = '⚠️ Primero guarda tu ACCESS_KEY.';
            return;
        }
        if (!texto) {
            out.innerText = '⚠️ Escribe un mensaje.';
            return;
        }
        out.innerText = '⏳ Enviando...';
        try {
            // 1. Obtener el chat_id del último mensaje recibido
            const r1 = await fetch(TG_PROXY_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + key },
                body: JSON.stringify({ method: 'getUpdates', params: {} })
            });
            const j1 = await r1.json();

            let chatId = null;
            if (j1.ok && j1.result && j1.result.length > 0) {
                const ultimo = j1.result[j1.result.length - 1];
                chatId = ultimo.message?.chat?.id;
            }

            if (!chatId) {
                out.innerText = '⚠️ No hay chat activo.\n\n💡 Abre Telegram, busca ' + TG_BOT_USERNAME + ' y envíale un mensaje primero (ej: "hola"). Luego vuelve a intentar.';
                return;
            }

            // 2. Enviar el mensaje
            const r2 = await fetch(TG_PROXY_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + key },
                body: JSON.stringify({
                    method: 'sendMessage',
                    params: { chat_id: chatId, text: texto }
                })
            });
            const j2 = await r2.json();

            if (j2.ok) {
                out.innerText = `✅ Mensaje enviado al chat ${chatId}:\n"${texto}"`;
                input.value = '';
            } else {
                out.innerText = '❌ Error al enviar:\n' + JSON.stringify(j2, null, 2);
            }
        } catch (e) {
            out.innerText = '❌ Error: ' + e.message;
        }
    },

    limpiarTelegram: () => {
        document.getElementById('telegram-resultados').innerText = '⏳ Sin datos aún. Pulsa "Cargar mensajes".';
        document.getElementById('tg-envio').value = '';
    }
};

// ====== UTILIDAD ======
function feedback(msg, ok) {
    const s = document.getElementById("estado");
    s.innerText = (ok ? "✅ " : "❌ ") + msg;
    s.style.color = ok ? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 5000);
}