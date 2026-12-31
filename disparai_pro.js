(function() {
    const PANEL_ID = 'sistema-disparai-pro';
    const STORAGE_KEY = 'disparai_pro_state_v2';
    const IDB_NAME = 'DisparAI_Pro_MediaDB';
    const IDB_STORE = 'attached_medias';

    if (document.getElementById(PANEL_ID)) document.getElementById(PANEL_ID).remove();
    if (document.getElementById(PANEL_ID + '-fab')) document.getElementById(PANEL_ID + '-fab').remove();

    const host = document.createElement('div');
    host.id = PANEL_ID;
    document.body.appendChild(host);
    const shadow = host.attachShadow({ mode: 'open' });

    const GOOGLE_APPS_SCRIPT_CODE = [
        'function doGet(e) {',
        '  var lock = LockService.getScriptLock();',
        '  var statusMsg = "Conexão ativa. Aguardando registros de envio...";',
        '  var badgeColor = "#6ea8fe";',
        '  try {',
        '    lock.waitLock(10000);',
        '    var params = (e && e.parameter) ? e.parameter : {};',
        '    var action = params.action || "ping";',
        '    var ss = SpreadsheetApp.getActiveSpreadsheet();',
        '    var sheet = ss.getSheetByName("DisparAI_Progresso");',
        '    if (!sheet) {',
        '      sheet = ss.insertSheet("DisparAI_Progresso");',
        '    }',
        '    if (sheet.getLastRow() === 0) {',
        '      sheet.appendRow(["Telefone", "Nome", "Codigo", "Status", "Data_Hora", "Tentativas", "Observacao"]);',
        '      var headerRange = sheet.getRange(1, 1, 1, 7);',
        '      headerRange.setFontWeight("bold").setBackground("#181b22").setFontColor("#ffffff");',
        '      sheet.setFrozenRows(1);',
        '    }',
        '    var items = [];',
        '    if (action === "upsert" && params.id) {',
        '      items.push({',
        '        id: params.id,',
        '        name: params.name || "Cliente",',
        '        code: params.code || "",',
        '        status: params.status || "PENDENTE",',
        '        time: params.time || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm:ss"),',
        '        attempts: params.attempts || "1",',
        '        detail: params.detail || ""',
        '      });',
        '    } else if (action === "batch" && params.data) {',
        '      items = JSON.parse(params.data);',
        '    }',
        '    if (items.length > 0) {',
        '      var lastRow = sheet.getLastRow();',
        '      var phoneMap = {};',
        '      if (lastRow > 1) {',
        '        var existingPhones = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();',
        '        for (var i = 0; i < existingPhones.length; i++) {',
        '          var p = String(existingPhones[i][0]).replace(/^\\\'/, "").trim();',
        '          if (p) phoneMap[p] = i + 2;',
        '        }',
        '      }',
        '      for (var j = 0; j < items.length; j++) {',
        '        var it = items[j];',
        '        var cleanId = String(it.id).trim();',
        '        var rowValues = ["\'" + cleanId, it.name, it.code || "", it.status, it.time, it.attempts || 1, it.detail || ""];',
        '        var targetRow = phoneMap[cleanId];',
        '        if (targetRow) {',
        '          sheet.getRange(targetRow, 1, 1, 7).setValues([rowValues]);',
        '        } else {',
        '          sheet.appendRow(rowValues);',
        '          targetRow = sheet.getLastRow();',
        '          phoneMap[cleanId] = targetRow;',
        '        }',
        '        var statusCell = sheet.getRange(targetRow, 4);',
        '        if (it.status === "ENVIADO") statusCell.setBackground("#d9ead3").setFontColor("#134f25").setFontWeight("bold");',
        '        else if (it.status === "SEM WHATSAPP") statusCell.setBackground("#fff2cc").setFontColor("#7f6000").setFontWeight("bold");',
        '        else if (it.status === "ERRO" || it.status === "INTERROMPIDO") statusCell.setBackground("#f4cccc").setFontColor("#990000").setFontWeight("bold");',
        '        else statusCell.setBackground("#efefef").setFontColor("#333333").setFontWeight("normal");',
        '      }',
        '      var last = items[items.length - 1];',
        '      statusMsg = items.length === 1',
        '        ? ("Atualizado: " + last.name + " (" + last.id + ") — " + last.status)',
        '        : ("Planilha atualizada: " + items.length + " contatos sincronizados.");',
        '      badgeColor = "#4ade80";',
        '    }',
        '  } catch (err) {',
        '    statusMsg = "Falha na atualização: " + err.toString();',
        '    badgeColor = "#f87171";',
        '  } finally {',
        '    try { lock.releaseLock(); } catch (e) {}',
        '  }',
        '  var html = "<!DOCTYPE html><html><head><meta charset=\'utf-8\'><title>Sincronização DisparAI</title>" +',
        '    "<style>body{margin:0;padding:18px;background:#111318;color:#f1f3f9;font-family:Segoe UI,Roboto,sans-serif;}" +',
        '    ".card{background:#181b22;border:1px solid rgba(255,255,255,0.1);border-radius:14px;padding:16px;}" +',
        '    ".dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:8px;background:" + badgeColor + ";}" +',
        '    ".title{font-size:12px;font-weight:700;color:" + badgeColor + ";text-transform:uppercase;letter-spacing:0.5px;}" +',
        '    ".msg{font-size:13px;color:#f1f3f9;margin-top:10px;line-height:1.45;word-break:break-word;}" +',
        '    ".sub{font-size:11px;color:#9ba3b5;margin-top:10px;}</style></head><body>" +',
        '    "<div class=\'card\'><div class=\'title\'><span class=\'dot\'></span>Sincronização com Planilha Google</div>" +',
        '    "<div class=\'msg\'>" + statusMsg + "</div>" +',
        '    "<div class=\'sub\'>Última atualização às " + new Date().toLocaleTimeString() + " • Mantenha esta janela aberta durante os envios.</div></div></body></html>";',
        '  return HtmlService.createHtmlOutput(html).setTitle("DisparAI — Planilha Google");',
        '}'
    ].join('\n');

    const style = document.createElement('style');
    style.textContent = `
        :host {
            all: initial;
            --bg-app: #111318;
            --bg-surface: #171a21;
            --bg-card: #1e222b;
            --bg-card-hover: #252a35;
            --bg-input: #12151b;
            --border-subtle: rgba(255, 255, 255, 0.08);
            --border-strong: rgba(255, 255, 255, 0.16);

            --text-primary: #f1f3f9;
            --text-secondary: #9ca3b5;
            --text-muted: #6e7689;

            --accent: #6ea8fe;
            --accent-hover: #8bb9fe;
            --accent-soft: rgba(110, 168, 254, 0.14);

            --success: #4ade80;
            --success-soft: rgba(74, 222, 128, 0.13);

            --warning: #fbbf24;
            --warning-soft: rgba(251, 191, 36, 0.13);

            --danger: #f87171;
            --danger-soft: rgba(248, 113, 113, 0.13);

            --purple: #c084fc;
            --purple-soft: rgba(192, 132, 252, 0.13);

            --radius-sm: 8px;
            --radius-md: 12px;
            --radius-lg: 16px;
            --radius-xl: 20px;

            --shadow-panel: 8px 0 36px rgba(0, 0, 0, 0.55);
            --shadow-card: 0 8px 24px rgba(0, 0, 0, 0.28);
            font-family: "Inter", "Google Sans", "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
        }

        * {
            box-sizing: border-box;
        }

        .ui-container {
            position: fixed;
            top: 0;
            left: 0;
            height: 100vh;
            background: var(--bg-surface);
            z-index: 2147483647;
            color: var(--text-primary);
            display: flex;
            transition: transform 0.38s cubic-bezier(0.2, 0, 0, 1), width 0.38s cubic-bezier(0.2, 0, 0, 1), background 0.3s ease;
            overflow: hidden;
        }

        .state-fullscreen {
            width: 100vw;
            background: radial-gradient(circle at 50% 0%, rgba(110, 168, 254, 0.12), transparent 55%), rgba(13, 15, 20, 0.96);
            backdrop-filter: blur(16px);
            align-items: center;
            justify-content: center;
        }

        .state-sidebar {
            width: clamp(370px, 440px, 100vw);
            box-shadow: var(--shadow-panel);
            border-right: 1px solid var(--border-subtle);
        }

        .state-hidden {
            width: 440px;
            transform: translateX(-105%);
        }

        .fullscreen-overlay {
            display: none;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            width: 100%;
            height: 100%;
            padding: 24px;
            position: relative;
        }

        .state-fullscreen .fullscreen-overlay {
            display: flex;
            animation: fadeIn 0.32s ease-out;
        }

        .fs-box {
            display: flex;
            flex-direction: column;
            align-items: center;
            width: 100%;
            max-width: 520px;
        }

        .fs-brand-badge {
            width: 52px;
            height: 52px;
            border-radius: 16px;
            background: linear-gradient(135deg, rgba(110, 168, 254, 0.2), rgba(192, 132, 252, 0.2));
            border: 1px solid rgba(110, 168, 254, 0.3);
            display: flex;
            align-items: center;
            justify-content: center;
            color: var(--accent);
            margin-bottom: 18px;
        }

        .fs-title {
            margin: 0 0 8px 0;
            font-size: 36px;
            font-weight: 700;
            letter-spacing: -0.5px;
            background: linear-gradient(90deg, #8bb9fe, #c084fc);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }

        .fs-subtitle {
            margin: 0 0 32px 0;
            font-size: 15px;
            font-weight: 400;
            color: var(--text-secondary);
        }

        .speed-grid {
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 14px;
            width: 100%;
        }

        .speed-card {
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-lg);
            padding: 20px 22px;
            cursor: pointer;
            transition: all 0.2s ease;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 14px;
        }

        .speed-card:hover {
            background: var(--bg-card-hover);
            border-color: var(--border-strong);
            transform: translateY(-2px);
            box-shadow: var(--shadow-card);
        }

        .speed-card.selected {
            border-color: var(--accent);
            box-shadow: 0 0 0 1px var(--accent);
        }

        .speed-card-left {
            display: flex;
            align-items: center;
            gap: 14px;
        }

        .speed-icon {
            width: 38px;
            height: 38px;
            border-radius: 10px;
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
        }

        .speed-card[data-speed="turbo"] .speed-icon { background: var(--danger-soft); color: var(--danger); }
        .speed-card[data-speed="rapido"] .speed-icon { background: var(--warning-soft); color: var(--warning); }
        .speed-card[data-speed="normal"] .speed-icon { background: var(--success-soft); color: var(--success); }
        .speed-card[data-speed="seguro"] .speed-icon { background: var(--purple-soft); color: var(--purple); }

        .speed-card:hover[data-speed="turbo"] { border-color: rgba(248, 113, 113, 0.45); }
        .speed-card:hover[data-speed="rapido"] { border-color: rgba(251, 191, 36, 0.45); }
        .speed-card:hover[data-speed="normal"] { border-color: rgba(74, 222, 128, 0.45); }
        .speed-card:hover[data-speed="seguro"] { border-color: rgba(192, 132, 252, 0.45); }

        .card-title {
            font-size: 16px;
            font-weight: 600;
            color: var(--text-primary);
            letter-spacing: 0.1px;
        }

        .speed-arrow {
            color: var(--text-muted);
            transition: transform 0.2s ease, color 0.2s ease;
        }

        .speed-card:hover .speed-arrow {
            transform: translateX(3px);
            color: var(--text-primary);
        }

        .btn-return-panel {
            margin-top: 22px;
            background: transparent;
            border: 1px solid var(--border-subtle);
            color: var(--text-secondary);
            padding: 9px 18px;
            border-radius: 999px;
            font-size: 12.5px;
            font-weight: 500;
            cursor: pointer;
            display: none;
            align-items: center;
            gap: 8px;
            transition: all 0.2s;
        }

        .btn-return-panel:hover {
            border-color: var(--border-strong);
            color: var(--text-primary);
            background: var(--bg-card);
        }

        .fs-footer {
            position: absolute;
            bottom: 24px;
            font-size: 13px;
            max-width: 85%;
            text-align: center;
            line-height: 1.5;
            color: var(--text-secondary);
        }

        .app-layout {
            display: flex;
            flex-direction: column;
            width: 100%;
            height: 100%;
        }

        .state-fullscreen .app-layout {
            display: none;
        }

        .header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 14px 18px;
            background: var(--bg-app);
            border-bottom: 1px solid var(--border-subtle);
            flex-shrink: 0;
        }

        .brand {
            display: flex;
            align-items: center;
            gap: 10px;
        }

        .brand-logo {
            width: 30px;
            height: 30px;
            border-radius: 9px;
            background: linear-gradient(135deg, rgba(110, 168, 254, 0.22), rgba(192, 132, 252, 0.22));
            border: 1px solid rgba(110, 168, 254, 0.3);
            display: flex;
            align-items: center;
            justify-content: center;
            color: var(--accent);
        }

        .brand h2 {
            margin: 0;
            font-size: 16px;
            font-weight: 700;
            letter-spacing: -0.2px;
            color: var(--text-primary);
        }

        .speed-pill-header {
            display: inline-flex;
            align-items: center;
            gap: 5px;
            font-size: 11px;
            font-weight: 600;
            padding: 4px 10px;
            border-radius: 999px;
            cursor: pointer;
            border: 1px solid transparent;
            transition: all 0.2s;
            background: var(--bg-card);
            color: var(--text-primary);
        }

        .speed-pill-header:hover {
            filter: brightness(1.12);
        }

        .speed-pill-header.turbo { background: var(--danger-soft); color: var(--danger); border-color: rgba(248, 113, 113, 0.28); }
        .speed-pill-header.rapido { background: var(--warning-soft); color: var(--warning); border-color: rgba(251, 191, 36, 0.28); }
        .speed-pill-header.normal { background: var(--success-soft); color: var(--success); border-color: rgba(74, 222, 128, 0.28); }
        .speed-pill-header.seguro { background: var(--purple-soft); color: var(--purple); border-color: rgba(192, 132, 252, 0.28); }

        .header-actions {
            display: flex;
            align-items: center;
            gap: 4px;
        }

        .btn-icon {
            width: 32px;
            height: 32px;
            background: transparent;
            border: none;
            color: var(--text-secondary);
            cursor: pointer;
            border-radius: var(--radius-sm);
            display: flex;
            align-items: center;
            justify-content: center;
            transition: all 0.15s;
        }

        .btn-icon:hover {
            background: var(--bg-card);
            color: var(--text-primary);
        }

        .btn-icon.btn-close:hover {
            background: var(--danger-soft);
            color: var(--danger);
        }

        .status-strip {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 6px 18px;
            background: var(--bg-app);
            border-bottom: 1px solid var(--border-subtle);
            font-size: 11px;
            color: var(--text-secondary);
            flex-shrink: 0;
            gap: 8px;
        }

        .status-left {
            display: flex;
            align-items: center;
            gap: 7px;
            min-width: 0;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }

        .status-dot {
            width: 6px;
            height: 6px;
            border-radius: 50%;
            background: var(--success);
            flex-shrink: 0;
        }

        .sheets-chip {
            display: inline-flex;
            align-items: center;
            gap: 5px;
            padding: 2px 9px;
            border-radius: 999px;
            font-size: 10.5px;
            font-weight: 600;
            cursor: pointer;
            border: 1px solid var(--border-subtle);
            background: var(--bg-surface);
            color: var(--text-secondary);
            transition: all 0.15s;
            flex-shrink: 0;
        }

        .sheets-chip:hover {
            border-color: var(--accent);
            color: var(--accent);
        }

        .sheets-chip.connected {
            background: var(--success-soft);
            color: var(--success);
            border-color: rgba(74, 222, 128, 0.3);
        }

        .sheets-chip.pending-sync {
            background: var(--warning-soft);
            color: var(--warning);
            border-color: rgba(251, 191, 36, 0.3);
        }

        .top-nav {
            display: grid;
            grid-template-columns: repeat(5, 1fr);
            background: var(--bg-app);
            border-bottom: 1px solid var(--border-subtle);
            padding: 0 8px;
            flex-shrink: 0;
        }

        .tab {
            background: transparent;
            border: none;
            border-bottom: 2px solid transparent;
            color: var(--text-secondary);
            padding: 11px 4px 10px;
            cursor: pointer;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            gap: 5px;
            font-size: 11px;
            font-weight: 600;
            transition: all 0.18s ease;
            position: relative;
        }

        .tab:hover {
            color: var(--text-primary);
            background: rgba(255, 255, 255, 0.02);
        }

        .tab.active {
            color: var(--accent);
            border-bottom-color: var(--accent);
        }

        .tab-badge {
            position: absolute;
            top: 5px;
            right: 8px;
            min-width: 16px;
            height: 15px;
            padding: 0 4px;
            border-radius: 999px;
            background: var(--accent-soft);
            color: var(--accent);
            border: 1px solid rgba(110, 168, 254, 0.3);
            font-size: 9.5px;
            font-weight: 700;
            display: none;
            align-items: center;
            justify-content: center;
        }

        .tab-panel {
            display: none;
            flex-direction: column;
            flex: 1;
            min-height: 0;
            background: var(--bg-surface);
        }

        .tab-panel.active {
            display: flex;
            animation: fadeIn 0.2s ease-out;
        }

        .panel-scroll {
            flex: 1;
            overflow-y: auto;
            padding: 16px 18px;
            display: flex;
            flex-direction: column;
            gap: 14px;
            min-height: 0;
        }

        .panel-footer {
            padding: 12px 18px;
            background: var(--bg-app);
            border-top: 1px solid var(--border-subtle);
            display: flex;
            flex-direction: column;
            gap: 8px;
            flex-shrink: 0;
        }

        .panel-footer-row {
            display: flex;
            gap: 8px;
        }

        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(4px); }
            to { opacity: 1; transform: translateY(0); }
        }

        .section-card {
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-md);
            padding: 14px;
            display: flex;
            flex-direction: column;
            gap: 12px;
        }

        .section-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 8px;
        }

        .section-title {
            font-size: 12px;
            font-weight: 600;
            color: var(--text-primary);
            letter-spacing: 0.1px;
        }

        .section-subtitle {
            font-size: 11.5px;
            color: var(--text-secondary);
            line-height: 1.45;
        }

        .notice-banner {
            display: none;
            background: var(--accent-soft);
            border: 1px solid rgba(110, 168, 254, 0.3);
            border-radius: var(--radius-md);
            padding: 11px 13px;
            font-size: 12px;
            line-height: 1.45;
            color: var(--text-primary);
            align-items: flex-start;
            justify-content: space-between;
            gap: 10px;
        }

        .notice-banner b {
            color: var(--accent);
        }

        .notice-close {
            background: none;
            border: none;
            color: var(--text-secondary);
            cursor: pointer;
            font-size: 16px;
            line-height: 1;
            padding: 0 2px;
        }

        .progress-top {
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            gap: 8px;
        }

        .progress-info {
            font-size: 12px;
            font-weight: 600;
            color: var(--text-primary);
        }

        .timer-inline {
            display: flex;
            align-items: center;
            gap: 5px;
            font-size: 11.5px;
            color: var(--text-secondary);
            font-variant-numeric: tabular-nums;
        }

        .timer-inline strong {
            color: var(--text-primary);
            font-weight: 600;
        }

        .progress-track {
            width: 100%;
            height: 6px;
            background: var(--bg-input);
            border-radius: 999px;
            overflow: hidden;
        }

        .progress-fill {
            height: 100%;
            width: 0%;
            background: linear-gradient(90deg, var(--accent), var(--success));
            border-radius: 999px;
            transition: width 0.35s ease;
        }

        .metrics-row {
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 8px;
        }

        .metric-box {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-sm);
            padding: 9px 8px;
            display: flex;
            flex-direction: column;
            align-items: center;
            text-align: center;
            gap: 2px;
        }

        .metric-val {
            font-size: 17px;
            font-weight: 700;
            color: var(--text-primary);
            font-variant-numeric: tabular-nums;
        }

        .metric-label {
            font-size: 10px;
            font-weight: 500;
            color: var(--text-secondary);
            white-space: nowrap;
        }

        #st-sent { color: var(--success); }
        #st-nowa { color: var(--warning); }
        #st-err { color: var(--danger); }

        .btn-retry-banner {
            display: none;
            background: var(--danger-soft);
            border: 1px solid rgba(248, 113, 113, 0.3);
            color: var(--danger);
            padding: 8px 12px;
            border-radius: var(--radius-sm);
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
            align-items: center;
            justify-content: center;
            gap: 6px;
            transition: all 0.15s;
        }

        .btn-retry-banner:hover {
            background: rgba(248, 113, 113, 0.2);
        }

        .token-bar {
            display: flex;
            align-items: center;
            gap: 6px;
        }

        .token-chip {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            color: var(--accent);
            padding: 3px 8px;
            border-radius: 6px;
            font-size: 11px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.15s;
        }

        .token-chip:hover {
            background: var(--accent-soft);
            border-color: rgba(110, 168, 254, 0.4);
        }

        textarea, input[type="text"], input[type="url"] {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-sm);
            padding: 10px 12px;
            color: var(--text-primary);
            font-size: 13px;
            line-height: 1.5;
            width: 100%;
            outline: none;
            font-family: inherit;
            transition: border-color 0.18s, box-shadow 0.18s;
        }

        textarea::placeholder, input::placeholder {
            color: var(--text-muted);
        }

        textarea {
            resize: vertical;
            min-height: 86px;
        }

        textarea:focus, input[type="text"]:focus, input[type="url"]:focus {
            border-color: var(--accent);
            box-shadow: 0 0 0 2px rgba(110, 168, 254, 0.15);
        }

        .msg-variant {
            position: relative;
            display: flex;
            flex-direction: column;
            gap: 5px;
        }

        .msg-variant-top {
            display: flex;
            justify-content: space-between;
            align-items: center;
        }

        .msg-variant-label {
            font-size: 11px;
            font-weight: 500;
            color: var(--text-secondary);
        }

        .btn-remove-msg {
            background: transparent;
            border: none;
            color: var(--text-muted);
            font-size: 11px;
            font-weight: 500;
            cursor: pointer;
            padding: 2px 6px;
            border-radius: 4px;
            transition: all 0.15s;
        }

        .btn-remove-msg:hover {
            color: var(--danger);
            background: var(--danger-soft);
        }

        .btn-dashed {
            background: transparent;
            border: 1px dashed var(--border-strong);
            color: var(--text-secondary);
            padding: 8px 12px;
            border-radius: var(--radius-sm);
            cursor: pointer;
            font-size: 12px;
            font-weight: 600;
            transition: all 0.15s;
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 6px;
        }

        .btn-dashed:hover {
            border-color: var(--accent);
            color: var(--accent);
            background: var(--accent-soft);
        }

        .hint-text {
            font-size: 11px;
            color: var(--text-muted);
            line-height: 1.4;
        }

        .media-header-actions {
            display: flex;
            align-items: center;
            gap: 8px;
        }

        .btn-small-action {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            color: var(--text-primary);
            padding: 5px 10px;
            border-radius: 6px;
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
            display: inline-flex;
            align-items: center;
            gap: 6px;
            transition: all 0.15s;
        }

        .btn-small-action:hover {
            border-color: var(--accent);
            color: var(--accent);
            background: var(--accent-soft);
        }

        .btn-text-danger {
            background: none;
            border: none;
            color: var(--danger);
            font-size: 11px;
            font-weight: 600;
            cursor: pointer;
            padding: 4px 6px;
            border-radius: 4px;
        }

        .btn-text-danger:hover {
            background: var(--danger-soft);
        }

        .media-list {
            display: flex;
            flex-direction: column;
            gap: 6px;
        }

        .media-empty {
            font-size: 12px;
            color: var(--text-muted);
            padding: 8px 10px;
            background: var(--bg-input);
            border-radius: var(--radius-sm);
            border: 1px solid var(--border-subtle);
        }

        .media-item {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 10px;
            padding: 7px 10px;
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-sm);
            font-size: 12px;
        }

        .media-item-name {
            color: var(--text-primary);
            font-weight: 500;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            flex: 1;
        }

        .media-item-size {
            color: var(--text-muted);
            font-size: 11px;
            flex-shrink: 0;
        }

        .media-item-remove {
            background: none;
            border: none;
            color: var(--text-muted);
            cursor: pointer;
            font-size: 15px;
            line-height: 1;
            padding: 2px 4px;
            border-radius: 4px;
        }

        .media-item-remove:hover {
            color: var(--danger);
            background: var(--danger-soft);
        }

        .btn-primary {
            background: var(--accent);
            border: none;
            padding: 13px 16px;
            border-radius: var(--radius-md);
            color: #0b0e14;
            font-weight: 700;
            cursor: pointer;
            font-size: 13px;
            letter-spacing: 0.2px;
            transition: all 0.18s ease;
            width: 100%;
            display: flex;
            justify-content: center;
            align-items: center;
            gap: 8px;
        }

        .btn-primary:hover {
            background: var(--accent-hover);
            transform: translateY(-1px);
        }

        .btn-primary.is-running {
            background: var(--danger);
            color: #ffffff;
        }

        .btn-primary.is-running:hover {
            filter: brightness(1.08);
        }

        .btn-secondary {
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            padding: 11px 14px;
            border-radius: var(--radius-sm);
            color: var(--text-primary);
            font-weight: 600;
            cursor: pointer;
            font-size: 12.5px;
            transition: all 0.15s;
            width: 100%;
            display: flex;
            justify-content: center;
            align-items: center;
            gap: 7px;
        }

        .btn-secondary:hover {
            background: var(--bg-card-hover);
            border-color: var(--border-strong);
        }

        .btn-danger-soft {
            background: transparent;
            border: 1px solid rgba(248, 113, 113, 0.35);
            padding: 11px 14px;
            border-radius: var(--radius-sm);
            color: var(--danger);
            font-weight: 600;
            cursor: pointer;
            font-size: 12.5px;
            transition: all 0.15s;
            width: 100%;
            display: flex;
            justify-content: center;
            align-items: center;
            gap: 7px;
        }

        .btn-danger-soft:hover {
            background: var(--danger-soft);
        }

        .anti-idle-note {
            display: none;
            align-items: center;
            justify-content: center;
            gap: 6px;
            font-size: 11px;
            color: var(--success);
            font-weight: 500;
        }

        .filter-pills {
            display: flex;
            flex-wrap: wrap;
            gap: 6px;
        }

        .filter-pill {
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            color: var(--text-secondary);
            padding: 5px 10px;
            border-radius: 999px;
            font-size: 11px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.15s;
        }

        .filter-pill:hover {
            color: var(--text-primary);
            border-color: var(--border-strong);
        }

        .filter-pill.active {
            background: var(--accent-soft);
            border-color: rgba(110, 168, 254, 0.45);
            color: var(--accent);
        }

        .contact-list-box {
            flex: 1;
            min-height: 200px;
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-md);
            overflow-y: auto;
            display: flex;
            flex-direction: column;
        }

        .contact-row {
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 10px 12px;
            border-bottom: 1px solid var(--border-subtle);
            gap: 10px;
        }

        .contact-row:last-child {
            border-bottom: none;
        }

        .contact-meta {
            display: flex;
            flex-direction: column;
            gap: 3px;
            min-width: 0;
            flex: 1;
        }

        .contact-name {
            font-size: 12.5px;
            font-weight: 600;
            color: var(--text-primary);
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }

        .contact-sub {
            font-size: 11px;
            color: var(--text-secondary);
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }

        .contact-actions {
            display: flex;
            align-items: center;
            gap: 5px;
            flex-shrink: 0;
        }

        .st-badge {
            font-size: 10px;
            font-weight: 600;
            padding: 3px 8px;
            border-radius: 999px;
            white-space: nowrap;
        }

        .st-PENDENTE { background: rgba(255, 255, 255, 0.07); color: var(--text-secondary); }
        .st-EM_ENVIO { background: var(--accent-soft); color: var(--accent); }
        .st-ENVIADO { background: var(--success-soft); color: var(--success); }
        .st-SEM_WHATSAPP { background: var(--warning-soft); color: var(--warning); }
        .st-ERRO, .st-INTERROMPIDO { background: var(--danger-soft); color: var(--danger); }

        .btn-mini {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            color: var(--text-secondary);
            border-radius: 6px;
            padding: 4px 8px;
            font-size: 10.5px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.15s;
        }

        .btn-mini:hover {
            border-color: var(--accent);
            color: var(--accent);
        }

        .toggle-row {
            display: flex;
            align-items: flex-start;
            gap: 10px;
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-sm);
            padding: 11px 12px;
            cursor: pointer;
        }

        .toggle-row input {
            margin-top: 2px;
            accent-color: var(--accent);
            cursor: pointer;
        }

        .toggle-text {
            font-size: 11.5px;
            color: var(--text-secondary);
            line-height: 1.45;
        }

        .toggle-text b {
            color: var(--text-primary);
            display: block;
            margin-bottom: 2px;
            font-size: 12px;
        }

        .activity-box {
            flex: 1;
            min-height: 200px;
            background: var(--bg-card);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-md);
            overflow-y: auto;
            padding: 6px 12px;
        }

        .log-entry {
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
            gap: 10px;
            padding: 9px 0;
            border-bottom: 1px solid var(--border-subtle);
            font-size: 12px;
            line-height: 1.45;
        }

        .log-entry:last-child {
            border-bottom: none;
        }

        .log-left {
            display: flex;
            align-items: flex-start;
            gap: 8px;
            min-width: 0;
            flex: 1;
        }

        .log-dot {
            width: 7px;
            height: 7px;
            border-radius: 50%;
            margin-top: 5px;
            flex-shrink: 0;
            background: var(--text-muted);
        }

        .log-time {
            font-size: 10.5px;
            color: var(--text-muted);
            flex-shrink: 0;
            font-variant-numeric: tabular-nums;
        }

        ::-webkit-scrollbar { width: 6px; }
        ::-webkit-scrollbar-track { background: transparent; }
        ::-webkit-scrollbar-thumb { background: rgba(255, 255, 255, 0.12); border-radius: 10px; }
        ::-webkit-scrollbar-thumb:hover { background: rgba(255, 255, 255, 0.22); }

        .custom-dialog {
            position: fixed;
            top: 0;
            left: 0;
            width: 100vw;
            height: 100vh;
            background: rgba(10, 12, 16, 0.8);
            z-index: 2147483648;
            display: flex;
            align-items: center;
            justify-content: center;
            backdrop-filter: blur(6px);
        }

        .dialog-box {
            background: var(--bg-card);
            border: 1px solid var(--border-strong);
            border-radius: var(--radius-xl);
            padding: 24px;
            width: 360px;
            max-width: 92vw;
            max-height: 86vh;
            overflow-y: auto;
            box-shadow: 0 24px 48px rgba(0, 0, 0, 0.55);
            animation: fadeIn 0.18s ease-out;
        }

        .dialog-box.wide {
            width: 500px;
        }

        .dialog-title {
            font-weight: 700;
            font-size: 16px;
            margin-bottom: 8px;
            color: var(--text-primary);
        }

        .dialog-text {
            font-size: 13px;
            color: var(--text-secondary);
            margin-bottom: 20px;
            line-height: 1.55;
        }

        .dialog-buttons {
            display: flex;
            gap: 10px;
        }

        .code-preview {
            background: var(--bg-input);
            border: 1px solid var(--border-subtle);
            border-radius: var(--radius-sm);
            padding: 12px;
            font-family: "Consolas", monospace;
            font-size: 11px;
            color: var(--accent);
            max-height: 180px;
            overflow-y: auto;
            white-space: pre-wrap;
            margin-bottom: 16px;
        }
    `;
    shadow.appendChild(style);

    const fab = document.createElement('div');
    fab.id = PANEL_ID + '-fab';
    fab.title = "Abrir DisparAI";
    Object.assign(fab.style, {
        position: 'fixed', bottom: '22px', left: '22px', width: '52px', height: '52px',
        backgroundColor: '#181b22', border: '1px solid rgba(255,255,255,0.16)', borderRadius: '16px',
        display: 'none', alignItems: 'center', justifyContent: 'center',
        cursor: 'pointer', zIndex: '2147483648', boxShadow: '0 8px 24px rgba(0,0,0,0.5)',
        color: '#6ea8fe', transition: 'transform 0.2s ease'
    });
    fab.innerHTML = `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 2L11 13"></path><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>`;
    document.body.appendChild(fab);

    const ui = document.createElement('div');
    ui.id = 'main-wrapper';
    ui.className = 'ui-container state-fullscreen';
    ui.innerHTML = `
        <div class="fullscreen-overlay">
            <div class="fs-box">
                <div class="fs-brand-badge">
                    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 2L11 13"></path><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>
                </div>
                <h1 class="fs-title">DisparAI</h1>
                <p class="fs-subtitle">Selecione a velocidade de envio para iniciar</p>

                <div class="speed-grid">
                    <div class="speed-card" data-speed="turbo">
                        <div class="speed-card-left">
                            <div class="speed-icon">
                                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"></polygon></svg>
                            </div>
                            <span class="card-title">Turbo</span>
                        </div>
                        <svg class="speed-arrow" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"></polyline></svg>
                    </div>

                    <div class="speed-card" data-speed="rapido">
                        <div class="speed-card-left">
                            <div class="speed-icon">
                                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="13 17 18 12 13 7"></polyline><polyline points="6 17 11 12 6 7"></polyline></svg>
                            </div>
                            <span class="card-title">Rápido</span>
                        </div>
                        <svg class="speed-arrow" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"></polyline></svg>
                    </div>

                    <div class="speed-card" data-speed="normal">
                        <div class="speed-card-left">
                            <div class="speed-icon">
                                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><polyline points="12 6 12 12 16 14"></polyline></svg>
                            </div>
                            <span class="card-title">Normal</span>
                        </div>
                        <svg class="speed-arrow" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"></polyline></svg>
                    </div>

                    <div class="speed-card" data-speed="seguro">
                        <div class="speed-card-left">
                            <div class="speed-icon">
                                <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path></svg>
                            </div>
                            <span class="card-title">Seguro</span>
                        </div>
                        <svg class="speed-arrow" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"></polyline></svg>
                    </div>
                </div>

                <button id="btn-return-panel" class="btn-return-panel">
                    Voltar ao painel atual
                </button>
            </div>

            <div class="fs-footer">
                Disparador desenvolvido por Maikon Nattan, utilizando ferramentas de IA homologadas pelo Grupo Boticário.
            </div>
        </div>

        <div class="app-layout">
            <div class="header">
                <div class="brand">
                    <div class="brand-logo">
                        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 2L11 13"></path><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>
                    </div>
                    <h2>DisparAI</h2>
                    <button id="speed-indicator-pill" class="speed-pill-header normal" title="Alterar velocidade de envio">
                        <span id="speed-pill-text">Normal</span>
                        <svg width="11" height="11" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"></polyline></svg>
                    </button>
                </div>
                <div class="header-actions">
                    <button id="minimize-btn" class="btn-icon" title="Minimizar painel">
                        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="5" y1="12" x2="19" y2="12"></line></svg>
                    </button>
                    <button id="close-dr" class="btn-icon btn-close" title="Fechar painel">
                        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
                    </button>
                </div>
            </div>

            <div class="status-strip">
                <div class="status-left">
                    <span class="status-dot"></span>
                    <span id="autosave-label">Progresso salvo automaticamente</span>
                </div>
                <button id="header-sheets-pill" class="sheets-chip" title="Configurar integração com Planilha Google">
                    Planilha: Desativada
                </button>
            </div>

            <div class="top-nav">
                <button class="tab active" data-tab="disparo">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 2L11 13"></path><polygon points="22 2 15 22 11 13 2 9 22 2"></polygon></svg>
                    <span>Envio</span>
                </button>
                <button class="tab" data-tab="monitor">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M16 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="8.5" cy="7" r="4"></circle><polyline points="17 11 19 13 23 9"></polyline></svg>
                    <span>Contatos</span>
                    <span class="tab-badge" id="badge-monitor">0</span>
                </button>
                <button class="tab" data-tab="lista">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="12" y1="18" x2="12" y2="12"></line><line x1="9" y1="15" x2="15" y2="15"></line></svg>
                    <span>Lista</span>
                </button>
                <button class="tab" data-tab="sheets">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2" ry="2"></rect><line x1="3" y1="9" x2="21" y2="9"></line><line x1="3" y1="15" x2="21" y2="15"></line><line x1="9" y1="9" x2="9" y2="21"></line></svg>
                    <span>Planilha</span>
                </button>
                <button class="tab" data-tab="dados">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="16" y1="13" x2="8" y2="13"></line><line x1="16" y1="17" x2="8" y2="17"></line></svg>
                    <span>Registros</span>
                </button>
            </div>

            <div id="tab-disparo" class="tab-panel active">
                <div class="panel-scroll">
                    <div id="recovery-banner" class="notice-banner">
                        <div id="recovery-banner-text"></div>
                        <button class="notice-close" id="btn-close-recovery" title="Fechar aviso">&times;</button>
                    </div>

                    <div class="section-card">
                        <div class="progress-top">
                            <span class="progress-info" id="progress-pct">0% concluído (0/0)</span>
                            <span class="timer-inline">
                                <span id="timer-label">Tempo estimado:</span>
                                <strong id="dr-timer">00:00:00</strong>
                            </span>
                        </div>
                        <div class="progress-track">
                            <div class="progress-fill" id="progress-fill"></div>
                        </div>
                        <div class="metrics-row">
                            <div class="metric-box">
                                <span class="metric-val" id="st-pend">0</span>
                                <span class="metric-label">Pendentes</span>
                            </div>
                            <div class="metric-box">
                                <span class="metric-val" id="st-sent">0</span>
                                <span class="metric-label">Enviados</span>
                            </div>
                            <div class="metric-box">
                                <span class="metric-val" id="st-nowa">0</span>
                                <span class="metric-label">Sem WhatsApp</span>
                            </div>
                            <div class="metric-box">
                                <span class="metric-val" id="st-err">0</span>
                                <span class="metric-label">Com falha</span>
                            </div>
                        </div>
                        <button id="btn-retry-errors" class="btn-retry-banner"></button>
                    </div>

                    <div class="section-card">
                        <div class="section-header">
                            <span class="section-title">Mensagem</span>
                            <div class="token-bar">
                                <button type="button" id="btn-insert-name" class="token-chip" title="Inserir nome do contato na mensagem">+ Nome</button>
                                <button type="button" id="btn-insert-code" class="token-chip" title="Inserir código do contato na mensagem">+ Código</button>
                            </div>
                        </div>

                        <div id="msg-list" style="display: flex; flex-direction: column; gap: 10px;"></div>

                        <button id="btn-add-msg" class="btn-dashed">
                            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"></line><line x1="5" y1="12" x2="19" y2="12"></line></svg>
                            Adicionar variação de mensagem
                        </button>
                        <div id="msg-random-hint" class="hint-text" style="display:none;">
                            Quando houver mais de uma mensagem preenchida, o sistema alternará automaticamente entre elas a cada envio.
                        </div>
                    </div>

                    <div class="section-card">
                        <div class="section-header">
                            <span class="section-title">Arquivos anexados</span>
                            <div class="media-header-actions">
                                <button id="btn-clear-img" class="btn-text-danger" style="display:none;">Remover todos</button>
                                <label class="btn-small-action">
                                    <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"></path></svg>
                                    Selecionar arquivos
                                    <input type="file" id="dr-img-input" accept="image/*,video/*,application/pdf,audio/*,.doc,.docx,.xls,.xlsx,.ppt,.pptx,.txt,.csv,.zip" style="display:none;" multiple>
                                </label>
                            </div>
                        </div>
                        <div id="media-list" class="media-list">
                            <div class="media-empty">Nenhum arquivo selecionado.</div>
                        </div>
                    </div>
                </div>

                <div class="panel-footer">
                    <div id="dr-anti-idle-badge" class="anti-idle-note">
                        <svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path><polyline points="22 4 12 14.01 9 11.01"></polyline></svg>
                        Tela mantida ativa durante o envio
                    </div>
                    <button id="dr-start" class="btn-primary">
                        <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="5 3 19 12 5 21 5 3"></polygon></svg>
                        Iniciar envios
                    </button>
                </div>
            </div>

            <div id="tab-monitor" class="tab-panel">
                <div class="panel-scroll">
                    <input type="text" id="monitor-search" placeholder="Buscar por nome, telefone ou código...">

                    <div class="filter-pills" id="monitor-filters">
                        <button class="filter-pill active" data-filter="ALL">Todos (0)</button>
                        <button class="filter-pill" data-filter="PENDENTE">Pendentes (0)</button>
                        <button class="filter-pill" data-filter="ENVIADO">Enviados (0)</button>
                        <button class="filter-pill" data-filter="SEM WHATSAPP">Sem WhatsApp (0)</button>
                        <button class="filter-pill" data-filter="FALHAS">Com falha (0)</button>
                    </div>

                    <div class="contact-list-box" id="monitor-list">
                        <div style="padding:28px 16px; text-align:center; color:var(--text-muted); font-size:12.5px;">
                            Nenhum contato carregado no momento.
                        </div>
                    </div>
                </div>

                <div class="panel-footer">
                    <div class="panel-footer-row">
                        <button id="btn-copy-filtered" class="btn-secondary">Copiar lista exibida</button>
                        <button id="btn-requeue-failed" class="btn-secondary">Reenviar falhas</button>
                    </div>
                </div>
            </div>

            <div id="tab-lista" class="tab-panel">
                <div class="panel-scroll">
                    <div class="section-card" style="flex:1; display:flex; flex-direction:column;">
                        <div class="section-header">
                            <span class="section-title">Lista de contatos</span>
                            <span id="import-line-count" class="hint-text">0 linhas</span>
                        </div>
                        <div class="section-subtitle">
                            Insira um contato por linha. Telefone, nome e código são identificados automaticamente em qualquer ordem.
                        </div>
                        <textarea id="dr-import" style="flex:1; min-height:190px;" placeholder="Exemplos aceitos:&#10;&#10;69999999999 Maria Silva 58275&#10;Maria Silva 69999999999&#10;69999999999"></textarea>
                    </div>

                    <label class="toggle-row">
                        <input type="checkbox" id="chk-protect-sent" checked>
                        <div class="toggle-text">
                            <b>Manter histórico dos contatos atuais</b>
                            Adiciona apenas novos números e preserva o status dos contatos que já foram processados nesta campanha.
                        </div>
                    </label>
                </div>

                <div class="panel-footer">
                    <button id="dr-save" class="btn-primary">
                        Salvar lista de contatos
                    </button>
                </div>
            </div>

            <div id="tab-sheets" class="tab-panel">
                <div class="panel-scroll">
                    <div class="section-card">
                        <span class="section-title">Salvamento automático no navegador</span>
                        <div class="section-subtitle">
                            Todo o andamento da campanha é salvo automaticamente. Caso a página seja atualizada, basta abrir o painel novamente para retomar os envios do ponto em que parou.
                        </div>
                    </div>

                    <div class="section-card">
                        <div class="section-header">
                            <span class="section-title">Integração com Planilha Google</span>
                            <button id="btn-open-tutorial" class="btn-mini" style="color:var(--accent); border-color:rgba(110,168,254,0.35);">
                                Obter código da planilha
                            </button>
                        </div>
                        <div class="section-subtitle">
                            Atualize uma planilha em tempo real com o status de cada contato conforme os envios são realizados.
                        </div>
                        <input type="url" id="sheets-url-input" placeholder="Cole o endereço de integração da planilha (https://script.google.com/...)">

                        <label class="toggle-row">
                            <input type="checkbox" id="chk-sheets-enabled">
                            <div class="toggle-text">
                                <b>Atualizar planilha automaticamente</b>
                                Registra cada envio concluído, número sem WhatsApp ou falha diretamente na planilha conectada.
                            </div>
                        </label>

                        <div style="display:flex; gap:8px;">
                            <button id="btn-connect-bridge" class="btn-secondary">Conectar planilha</button>
                            <button id="btn-sync-all-sheets" class="btn-secondary">Enviar tudo agora</button>
                        </div>
                    </div>

                    <div class="section-card">
                        <span class="section-title">Cópia de segurança</span>
                        <div class="section-subtitle">
                            Salve uma cópia completa da campanha no seu computador ou carregue um arquivo salvo anteriormente.
                        </div>
                        <div style="display:flex; gap:8px;">
                            <button id="btn-export-json" class="btn-secondary">Salvar cópia</button>
                            <label class="btn-secondary" style="margin:0;">
                                Carregar cópia
                                <input type="file" id="input-import-json" accept=".json,application/json" style="display:none;">
                            </label>
                        </div>
                    </div>
                </div>
            </div>

            <div id="tab-dados" class="tab-panel">
                <div class="panel-scroll">
                    <div class="section-header">
                        <span class="section-title">Histórico de atividades</span>
                        <button id="btn-clear-logs" class="btn-mini">Limpar histórico</button>
                    </div>
                    <div class="activity-box" id="dr-logs"></div>
                </div>

                <div class="panel-footer">
                    <button id="dr-exp" class="btn-secondary">
                        Baixar relatório em planilha (CSV)
                    </button>
                    <button id="dr-reset" class="btn-danger-soft">
                        Iniciar nova campanha (limpar dados)
                    </button>
                </div>
            </div>
        </div>
    `;
    shadow.appendChild(ui);

    let app = {
        active: false,
        hasActiveSession: false,
        contacts: [],
        selectedMedias: [],
        currentSpeedMode: 'normal',
        runSendsCount: 0,
        wakeLock: null,
        startTime: null,
        logsHistory: [],
        monitorFilter: 'ALL',
        monitorQuery: '',
        lastFocusedTextarea: null,
        sheetsConfig: {
            enabled: false,
            webhookUrl: ''
        },
        bridgeWin: null,
        sheetsFlushTimer: null,
        sheetsFlushing: false,
        sheetsClosedWarned: false
    };

    const wrapper = shadow.getElementById('main-wrapper');
    const tabs = shadow.querySelectorAll('.tab');
    const speedCards = shadow.querySelectorAll('.speed-card');
    const speedPill = shadow.getElementById('speed-indicator-pill');
    const speedPillText = shadow.getElementById('speed-pill-text');
    const btnReturnPanel = shadow.getElementById('btn-return-panel');
    const msgList = shadow.getElementById('msg-list');
    const btnAddMsg = shadow.getElementById('btn-add-msg');
    const autosaveLabel = shadow.getElementById('autosave-label');
    const headerSheetsPill = shadow.getElementById('header-sheets-pill');

    const wait = (ms) => new Promise(r => setTimeout(r, ms));
    const randomWait = (min, max) => wait(Math.floor(Math.random() * (max - min + 1) + min));

    const STATUS_LABELS = {
        'PENDENTE': 'Pendente',
        'EM_ENVIO': 'Enviando',
        'ENVIADO': 'Enviado',
        'SEM WHATSAPP': 'Sem WhatsApp',
        'ERRO': 'Com falha',
        'INTERROMPIDO': 'Interrompido'
    };

    function formatDateTimeBR(dateInput) {
        const d = dateInput ? new Date(dateInput) : new Date();
        if (isNaN(d.getTime())) return '';
        const dd = String(d.getDate()).padStart(2, '0');
        const mm = String(d.getMonth() + 1).padStart(2, '0');
        const yyyy = d.getFullYear();
        const hh = String(d.getHours()).padStart(2, '0');
        const min = String(d.getMinutes()).padStart(2, '0');
        const ss = String(d.getSeconds()).padStart(2, '0');
        return `${dd}/${mm}/${yyyy} ${hh}:${min}:${ss}`;
    }

    function formatFileSize(bytes) {
        if (!bytes || bytes < 1024) return `${bytes || 0} B`;
        if (bytes < 1048576) return `${(bytes / 1024).toFixed(1)} KB`;
        return `${(bytes / 1048576).toFixed(1)} MB`;
    }

    function openMediaDB() {
        return new Promise((resolve, reject) => {
            if (!('indexedDB' in window)) return reject(new Error('Armazenamento indisponível'));
            const req = indexedDB.open(IDB_NAME, 1);
            req.onupgradeneeded = (e) => {
                const db = e.target.result;
                if (!db.objectStoreNames.contains(IDB_STORE)) {
                    db.createObjectStore(IDB_STORE);
                }
            };
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => reject(req.error);
        });
    }

    async function saveMediasToIDB(filesArray) {
        try {
            const db = await openMediaDB();
            const tx = db.transaction(IDB_STORE, 'readwrite');
            tx.objectStore(IDB_STORE).put(filesArray || [], 'current_files');
            return new Promise((res) => {
                tx.oncomplete = () => { db.close(); res(true); };
                tx.onerror = () => { db.close(); res(false); };
            });
        } catch (err) {
            return false;
        }
    }

    async function loadMediasFromIDB() {
        try {
            const db = await openMediaDB();
            const tx = db.transaction(IDB_STORE, 'readonly');
            const req = tx.objectStore(IDB_STORE).get('current_files');
            return new Promise((res) => {
                req.onsuccess = () => {
                    db.close();
                    res(Array.isArray(req.result) ? req.result : []);
                };
                req.onerror = () => { db.close(); res([]); };
            });
        } catch (err) {
            return [];
        }
    }

    async function clearMediasFromIDB() {
        try {
            const db = await openMediaDB();
            const tx = db.transaction(IDB_STORE, 'readwrite');
            tx.objectStore(IDB_STORE).clear();
            tx.oncomplete = () => db.close();
        } catch (err) {}
    }

    function collectCurrentMessages() {
        return Array.from(shadow.querySelectorAll('.dr-msg-input')).map(t => t.value);
    }

    function saveState() {
        try {
            const payload = {
                version: 2,
                savedAt: new Date().toISOString(),
                hasActiveSession: app.hasActiveSession || app.contacts.length > 0,
                currentSpeedMode: app.currentSpeedMode,
                runSendsCount: app.runSendsCount,
                startTime: app.startTime ? new Date(app.startTime).toISOString() : null,
                messages: collectCurrentMessages(),
                rawImportText: shadow.getElementById('dr-import')?.value || '',
                protectSent: shadow.getElementById('chk-protect-sent')?.checked !== false,
                sheetsConfig: app.sheetsConfig,
                contacts: app.contacts,
                logsHistory: app.logsHistory.slice(0, 120)
            };
            localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
            const nowTime = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
            if (autosaveLabel) autosaveLabel.innerText = `Progresso salvo às ${nowTime}`;
        } catch (err) {
            if (autosaveLabel) autosaveLabel.innerText = `Armazenamento local cheio`;
        }
    }

    let saveDebounceTimer = null;
    function scheduleSaveState() {
        if (saveDebounceTimer) clearTimeout(saveDebounceTimer);
        saveDebounceTimer = setTimeout(saveState, 300);
    }

    window.addEventListener('beforeunload', () => {
        if (app.contacts.length > 0 || collectCurrentMessages().some(m => m.trim().length > 0)) {
            saveState();
        }
    });

    function updateSheetsHeaderUI() {
        const unsyncedCount = app.contacts.filter(c => !c.sheetSynced).length;
        const isConfigured = app.sheetsConfig.enabled && app.sheetsConfig.webhookUrl.trim().length > 15;
        const bridgeAlive = !!(app.bridgeWin && !app.bridgeWin.closed);

        if (!isConfigured) {
            headerSheetsPill.className = 'sheets-chip';
            headerSheetsPill.innerText = 'Planilha: Desativada';
        } else if (bridgeAlive) {
            headerSheetsPill.className = 'sheets-chip connected';
            headerSheetsPill.innerText = unsyncedCount > 0 ? `Planilha: Sincronizando (${unsyncedCount})` : 'Planilha: Conectada';
        } else {
            headerSheetsPill.className = 'sheets-chip pending-sync';
            headerSheetsPill.innerText = unsyncedCount > 0 ? `Planilha: Reconectar (${unsyncedCount})` : 'Planilha: Aguardando';
        }
    }

    function openOrAttachSheetsBridge(forcePing = false) {
        const url = (app.sheetsConfig.webhookUrl || '').trim();
        if (!url || !url.startsWith('https://script.google.com/')) {
            customAlert('Endereço inválido', 'Informe um endereço válido gerado na Planilha Google (iniciado por https://script.google.com/).');
            return false;
        }
        try {
            const targetUrl = forcePing ? `${url}${url.includes('?') ? '&' : '?'}action=ping&ts=${Date.now()}` : 'about:blank';
            app.bridgeWin = window.open(targetUrl, 'DisparAI_Sheets_Bridge', 'width=400,height=230,left=24,top=24');
            if (!app.bridgeWin) {
                writeLog('O navegador bloqueou a janela da planilha. Permita pop-ups para ativar a sincronização.', 'warning');
                updateSheetsHeaderUI();
                return false;
            }
            app.sheetsClosedWarned = false;
            writeLog('Planilha Google conectada.', 'success');
            updateSheetsHeaderUI();
            scheduleSheetsFlush(800);
            return true;
        } catch (err) {
            writeLog('Não foi possível conectar à Planilha Google.', 'error');
            return false;
        }
    }

    function queueSheetsSync(contact) {
        if (contact) contact.sheetSynced = false;
        saveState();
        updateSheetsHeaderUI();
        if (!app.sheetsConfig.enabled || !app.sheetsConfig.webhookUrl) return;
        scheduleSheetsFlush(350);
    }

    function scheduleSheetsFlush(delayMs = 500) {
        if (app.sheetsFlushTimer) clearTimeout(app.sheetsFlushTimer);
        app.sheetsFlushTimer = setTimeout(flushSheetsQueue, delayMs);
    }

    async function flushSheetsQueue() {
        if (app.sheetsFlushing) return;
        if (!app.sheetsConfig.enabled || !app.sheetsConfig.webhookUrl) return;

        const pendingSync = app.contacts.filter(c => !c.sheetSynced);
        if (pendingSync.length === 0) {
            updateSheetsHeaderUI();
            return;
        }

        if (!app.bridgeWin || app.bridgeWin.closed) {
            if (!app.sheetsClosedWarned) {
                app.sheetsClosedWarned = true;
                writeLog('A janela de conexão da planilha foi fechada. O progresso segue salvo no navegador.', 'warning');
            }
            updateSheetsHeaderUI();
            return;
        }

        app.sheetsFlushing = true;
        try {
            const baseUrl = app.sheetsConfig.webhookUrl.trim();
            const sep = baseUrl.includes('?') ? '&' : '?';
            const batch = pendingSync.slice(0, 20);
            let targetUrl = '';

            if (batch.length === 1) {
                const c = batch[0];
                const params = new URLSearchParams({
                    action: 'upsert',
                    id: c.id,
                    name: c.name || 'Cliente',
                    code: c.code || '',
                    status: c.status,
                    time: formatDateTimeBR(c.updatedAt || new Date()),
                    attempts: String(c.attempts || 1),
                    detail: c.detail || '',
                    ts: String(Date.now())
                });
                targetUrl = `${baseUrl}${sep}${params.toString()}`;
            } else {
                const compact = batch.map(c => ({
                    id: c.id,
                    name: (c.name || 'Cliente').slice(0, 50),
                    code: c.code || '',
                    status: c.status,
                    time: formatDateTimeBR(c.updatedAt || new Date()),
                    attempts: c.attempts || 1,
                    detail: (c.detail || '').slice(0, 60)
                }));
                const params = new URLSearchParams({
                    action: 'batch',
                    data: JSON.stringify(compact),
                    ts: String(Date.now())
                });
                targetUrl = `${baseUrl}${sep}${params.toString()}`;
            }

            app.bridgeWin.location.replace(targetUrl);
            batch.forEach(c => { c.sheetSynced = true; });
            saveState();
            updateSheetsHeaderUI();
            await wait(2400);
        } catch (err) {
            writeLog('Aguardando reconexão com a Planilha Google.', 'warning');
        } finally {
            app.sheetsFlushing = false;
            if (app.contacts.some(c => !c.sheetSynced) && app.bridgeWin && !app.bridgeWin.closed) {
                scheduleSheetsFlush(600);
            }
        }
    }

    function customConfirm(title, text, onConfirm) {
        const dialog = document.createElement('div');
        dialog.className = 'custom-dialog';
        dialog.innerHTML = `
            <div class="dialog-box">
                <div class="dialog-title">${title}</div>
                <div class="dialog-text">${text}</div>
                <div class="dialog-buttons">
                    <button class="btn-secondary" id="dlg-cancel">Cancelar</button>
                    <button class="btn-primary" id="dlg-confirm">Confirmar</button>
                </div>
            </div>
        `;
        shadow.appendChild(dialog);
        dialog.querySelector('#dlg-cancel').onclick = () => dialog.remove();
        dialog.querySelector('#dlg-confirm').onclick = () => { onConfirm(); dialog.remove(); };
    }

    function customAlert(title, text) {
        const dialog = document.createElement('div');
        dialog.className = 'custom-dialog';
        dialog.innerHTML = `
            <div class="dialog-box">
                <div class="dialog-title">${title}</div>
                <div class="dialog-text">${text}</div>
                <button class="btn-primary" id="dlg-ok">Entendi</button>
            </div>
        `;
        shadow.appendChild(dialog);
        dialog.querySelector('#dlg-ok').onclick = () => dialog.remove();
    }

    function openSheetsScriptModal() {
        const dialog = document.createElement('div');
        dialog.className = 'custom-dialog';
        dialog.innerHTML = `
            <div class="dialog-box wide">
                <div class="dialog-title">Código de integração para Planilha Google</div>
                <div class="dialog-text" style="margin-bottom:12px;">
                    Na sua Planilha Google, acesse <b>Extensões &gt; Apps Script</b>, cole o código abaixo, publique em <b>Implantar &gt; Nova implantação &gt; App da Web</b> (acesso para <i>Qualquer pessoa</i>) e cole o endereço gerado no campo de integração.
                </div>
                <div class="code-preview" id="gas-code-box"></div>
                <div class="dialog-buttons">
                    <button class="btn-secondary" id="dlg-close-tut">Fechar</button>
                    <button class="btn-primary" id="dlg-copy-gas">Copiar código</button>
                </div>
            </div>
        `;
        shadow.appendChild(dialog);
        dialog.querySelector('#gas-code-box').textContent = GOOGLE_APPS_SCRIPT_CODE;
        dialog.querySelector('#dlg-close-tut').onclick = () => dialog.remove();
        dialog.querySelector('#dlg-copy-gas').onclick = async () => {
            const btn = dialog.querySelector('#dlg-copy-gas');
            try {
                await navigator.clipboard.writeText(GOOGLE_APPS_SCRIPT_CODE);
                btn.textContent = 'Código copiado';
                setTimeout(() => { btn.textContent = 'Copiar código'; }, 2000);
            } catch (e) {
                const range = document.createRange();
                range.selectNodeContents(dialog.querySelector('#gas-code-box'));
                const sel = window.getSelection();
                sel.removeAllRanges();
                sel.addRange(range);
                document.execCommand('copy');
                btn.textContent = 'Código copiado';
            }
        };
    }

    function refreshMessageVariantsUI() {
        const variants = shadow.querySelectorAll('.msg-variant');
        const total = variants.length;
        variants.forEach((v, idx) => {
            const lbl = v.querySelector('.msg-variant-label');
            const rmBtn = v.querySelector('.btn-remove-msg');
            if (lbl) lbl.textContent = total > 1 ? `Opção de mensagem ${idx + 1}` : 'Texto da mensagem';
            if (rmBtn) rmBtn.style.display = total > 1 ? 'inline-block' : 'none';
        });
        const hint = shadow.getElementById('msg-random-hint');
        if (hint) hint.style.display = total > 1 ? 'block' : 'none';
    }

    function addMsgVariant(value = '', focusInput = true) {
        const div = document.createElement('div');
        div.className = 'msg-variant';
        div.innerHTML = `
            <div class="msg-variant-top">
                <span class="msg-variant-label">Texto da mensagem</span>
                <button type="button" class="btn-remove-msg">Remover</button>
            </div>
            <textarea class="dr-msg-input" placeholder="Digite a mensagem que será enviada..."></textarea>
        `;
        const ta = div.querySelector('textarea');
        ta.value = value;
        ta.addEventListener('input', scheduleSaveState);
        ta.addEventListener('focus', () => { app.lastFocusedTextarea = ta; });

        div.querySelector('.btn-remove-msg').onclick = () => {
            div.remove();
            if (shadow.querySelectorAll('.msg-variant').length === 0) {
                addMsgVariant('', false);
            }
            app.lastFocusedTextarea = shadow.querySelector('.dr-msg-input');
            refreshMessageVariantsUI();
            saveState();
        };

        msgList.appendChild(div);
        app.lastFocusedTextarea = ta;
        refreshMessageVariantsUI();
        if (focusInput) ta.focus();
    }

    function insertVariableToken(token) {
        let ta = app.lastFocusedTextarea;
        if (!ta || !ta.isConnected) {
            ta = shadow.querySelector('.dr-msg-input');
        }
        if (!ta) return;
        const start = ta.selectionStart ?? ta.value.length;
        const end = ta.selectionEnd ?? ta.value.length;
        const before = ta.value.slice(0, start);
        const after = ta.value.slice(end);
        ta.value = before + token + after;
        const cursor = start + token.length;
        ta.focus();
        ta.setSelectionRange(cursor, cursor);
        scheduleSaveState();
    }

    shadow.getElementById('btn-insert-name').onclick = () => insertVariableToken(':re:');
    shadow.getElementById('btn-insert-code').onclick = () => insertVariableToken(':codigo:');
    btnAddMsg.onclick = () => { addMsgVariant('', true); saveState(); };

    addMsgVariant('', false);

    function renderLogElement(entry) {
        const box = shadow.getElementById('dr-logs');
        const el = document.createElement('div');
        el.className = 'log-entry';

        let dotColor = 'var(--text-muted)';
        let textColor = 'var(--text-primary)';
        if (entry.type === 'error') { dotColor = 'var(--danger)'; textColor = 'var(--danger)'; }
        else if (entry.type === 'success') { dotColor = 'var(--success)'; }
        else if (entry.type === 'warning') { dotColor = 'var(--warning)'; }
        else if (entry.type === 'blue') { dotColor = 'var(--accent)'; }

        const left = document.createElement('div');
        left.className = 'log-left';

        const dot = document.createElement('span');
        dot.className = 'log-dot';
        dot.style.background = dotColor;

        const spanMsg = document.createElement('span');
        spanMsg.style.color = textColor;
        spanMsg.textContent = entry.msg;

        left.appendChild(dot);
        left.appendChild(spanMsg);

        const spanTime = document.createElement('span');
        spanTime.className = 'log-time';
        spanTime.textContent = entry.time;

        el.appendChild(left);
        el.appendChild(spanTime);
        box.prepend(el);
    }

    function writeLog(msg, type = 'info', skipSave = false) {
        const entry = {
            msg,
            type,
            time: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' })
        };
        app.logsHistory.push(entry);
        if (app.logsHistory.length > 150) app.logsHistory.shift();
        renderLogElement(entry);
        if (!skipSave) scheduleSaveState();
    }

    shadow.getElementById('btn-clear-logs').onclick = () => {
        app.logsHistory = [];
        shadow.getElementById('dr-logs').innerHTML = '';
        writeLog('Histórico de atividades limpo.', 'info');
    };

    function applySpeedVisuals(mode) {
        app.currentSpeedMode = mode;
        const labels = {
            turbo: 'Turbo',
            rapido: 'Rápido',
            normal: 'Normal',
            seguro: 'Seguro'
        };
        speedPill.className = 'speed-pill-header ' + mode;
        speedPillText.innerText = labels[mode] || 'Normal';
        speedCards.forEach(card => {
            card.classList.toggle('selected', card.dataset.speed === mode);
        });
    }

    function updateStartButtonLabel() {
        const startBtn = shadow.getElementById('dr-start');
        if (app.active) {
            startBtn.classList.add('is-running');
            startBtn.innerHTML = `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><rect x="6" y="4" width="4" height="16"></rect><rect x="14" y="4" width="4" height="16"></rect></svg> Pausar envios`;
            return;
        }
        startBtn.classList.remove('is-running');
        const pendingCount = app.contacts.filter(c => c.status === 'PENDENTE').length;
        const processedCount = app.contacts.filter(c => c.status !== 'PENDENTE').length;
        const label = (processedCount > 0 && pendingCount > 0)
            ? `Retomar envios (${pendingCount} pendentes)`
            : `Iniciar envios`;
        startBtn.innerHTML = `<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="5 3 19 12 5 21 5 3"></polygon></svg> ${label}`;
    }

    function updateMediaUI() {
        const listEl = shadow.getElementById('media-list');
        const clearBtn = shadow.getElementById('btn-clear-img');
        const count = app.selectedMedias.length;

        listEl.innerHTML = '';
        if (count === 0) {
            clearBtn.style.display = 'none';
            listEl.innerHTML = `<div class="media-empty">Nenhum arquivo selecionado.</div>`;
            return;
        }

        clearBtn.style.display = 'inline-block';
        app.selectedMedias.forEach((file, idx) => {
            const item = document.createElement('div');
            item.className = 'media-item';

            const nameSpan = document.createElement('span');
            nameSpan.className = 'media-item-name';
            nameSpan.textContent = file.name || `Arquivo ${idx + 1}`;

            const sizeSpan = document.createElement('span');
            sizeSpan.className = 'media-item-size';
            sizeSpan.textContent = formatFileSize(file.size);

            const rmBtn = document.createElement('button');
            rmBtn.className = 'media-item-remove';
            rmBtn.title = 'Remover arquivo';
            rmBtn.innerHTML = '&times;';
            rmBtn.onclick = async () => {
                app.selectedMedias.splice(idx, 1);
                await saveMediasToIDB(app.selectedMedias);
                updateMediaUI();
                syncStats();
            };

            item.appendChild(nameSpan);
            item.appendChild(sizeSpan);
            item.appendChild(rmBtn);
            listEl.appendChild(item);
        });
    }

    function updateImportLineCounter() {
        const text = shadow.getElementById('dr-import')?.value || '';
        const count = text.split('\n').filter(l => l.trim().length > 0).length;
        const el = shadow.getElementById('import-line-count');
        if (el) el.textContent = count === 1 ? '1 linha preenchida' : `${count} linhas preenchidas`;
    }

    function renderMonitorList() {
        const listBox = shadow.getElementById('monitor-list');
        const q = (app.monitorQuery || '').toLowerCase().trim();
        const filter = app.monitorFilter;

        const counts = {
            ALL: app.contacts.length,
            PENDENTE: 0,
            ENVIADO: 0,
            'SEM WHATSAPP': 0,
            FALHAS: 0
        };

        app.contacts.forEach(c => {
            if (c.status === 'PENDENTE' || c.status === 'EM_ENVIO') counts.PENDENTE++;
            else if (c.status === 'ENVIADO') counts.ENVIADO++;
            else if (c.status === 'SEM WHATSAPP') counts['SEM WHATSAPP']++;
            else if (c.status === 'ERRO' || c.status === 'INTERROMPIDO') counts.FALHAS++;
        });

        shadow.querySelectorAll('#monitor-filters .filter-pill').forEach(pill => {
            const f = pill.dataset.filter;
            const labelMap = {
                ALL: `Todos (${counts.ALL})`,
                PENDENTE: `Pendentes (${counts.PENDENTE})`,
                ENVIADO: `Enviados (${counts.ENVIADO})`,
                'SEM WHATSAPP': `Sem WhatsApp (${counts['SEM WHATSAPP']})`,
                FALHAS: `Com falha (${counts.FALHAS})`
            };
            pill.textContent = labelMap[f] || f;
            pill.classList.toggle('active', f === filter);
        });

        const filtered = app.contacts.filter(c => {
            if (filter === 'PENDENTE' && c.status !== 'PENDENTE' && c.status !== 'EM_ENVIO') return false;
            if (filter === 'ENVIADO' && c.status !== 'ENVIADO') return false;
            if (filter === 'SEM WHATSAPP' && c.status !== 'SEM WHATSAPP') return false;
            if (filter === 'FALHAS' && c.status !== 'ERRO' && c.status !== 'INTERROMPIDO') return false;

            if (q) {
                const hay = `${c.name} ${c.id} ${c.code || ''} ${STATUS_LABELS[c.status] || c.status}`.toLowerCase();
                if (!hay.includes(q)) return false;
            }
            return true;
        });

        listBox.innerHTML = '';
        if (filtered.length === 0) {
            listBox.innerHTML = `<div style="padding:28px 16px; text-align:center; color:var(--text-muted); font-size:12.5px;">Nenhum contato encontrado para este filtro.</div>`;
            return;
        }

        const visibleSlice = filtered.slice(0, 200);
        const frag = document.createDocumentFragment();

        visibleSlice.forEach(c => {
            const row = document.createElement('div');
            row.className = 'contact-row';

            const meta = document.createElement('div');
            meta.className = 'contact-meta';

            const titleEl = document.createElement('div');
            titleEl.className = 'contact-name';
            titleEl.textContent = `${c.name}${c.code ? ' • Cód. ' + c.code : ''}`;

            const subEl = document.createElement('div');
            subEl.className = 'contact-sub';
            const timeInfo = c.updatedAt ? ` • ${new Date(c.updatedAt).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}` : '';
            const detailInfo = c.detail ? ` • ${c.detail}` : '';
            subEl.textContent = `${c.id}${timeInfo}${detailInfo}`;

            meta.appendChild(titleEl);
            meta.appendChild(subEl);

            const actions = document.createElement('div');
            actions.className = 'contact-actions';

            const badge = document.createElement('span');
            const statusClass = 'st-' + c.status.replace(/\s+/g, '_');
            badge.className = `st-badge ${statusClass}`;
            badge.textContent = STATUS_LABELS[c.status] || c.status;
            actions.appendChild(badge);

            if (c.status !== 'PENDENTE' && c.status !== 'EM_ENVIO') {
                const btnRequeue = document.createElement('button');
                btnRequeue.className = 'btn-mini';
                btnRequeue.title = 'Colocar novamente na fila de envio';
                btnRequeue.textContent = 'Reenviar';
                btnRequeue.onclick = () => {
                    c.status = 'PENDENTE';
                    c.detail = 'Recolocado na fila manualmente';
                    c.updatedAt = new Date().toISOString();
                    queueSheetsSync(c);
                    syncStats();
                };
                actions.appendChild(btnRequeue);
            }

            if (c.status === 'INTERROMPIDO' || c.status === 'PENDENTE' || c.status === 'ERRO') {
                const btnMarkSent = document.createElement('button');
                btnMarkSent.className = 'btn-mini';
                btnMarkSent.title = 'Marcar como enviado';
                btnMarkSent.textContent = '✓';
                btnMarkSent.onclick = () => {
                    c.status = 'ENVIADO';
                    c.detail = 'Confirmado manualmente';
                    c.updatedAt = new Date().toISOString();
                    queueSheetsSync(c);
                    syncStats();
                };
                actions.appendChild(btnMarkSent);
            }

            row.appendChild(meta);
            row.appendChild(actions);
            frag.appendChild(row);
        });

        if (filtered.length > 200) {
            const moreInfo = document.createElement('div');
            moreInfo.style.cssText = 'padding:10px; text-align:center; font-size:11px; color:var(--text-muted);';
            moreInfo.textContent = `Exibindo 200 de ${filtered.length} contatos. Utilize a busca acima para localizar um contato específico.`;
            frag.appendChild(moreInfo);
        }

        listBox.appendChild(frag);
    }

    function syncStats() {
        const pendingCount = app.contacts.filter(c => c.status === 'PENDENTE' || c.status === 'EM_ENVIO').length;
        const successCount = app.contacts.filter(c => c.status === 'ENVIADO').length;
        const noWaCount = app.contacts.filter(c => c.status === 'SEM WHATSAPP').length;
        const errCount = app.contacts.filter(c => c.status === 'ERRO' || c.status === 'INTERROMPIDO').length;
        const totalCount = app.contacts.length;
        const doneCount = totalCount - pendingCount;
        const pct = totalCount > 0 ? Math.round((doneCount / totalCount) * 100) : 0;

        shadow.getElementById('st-pend').innerText = pendingCount;
        shadow.getElementById('st-sent').innerText = successCount;
        shadow.getElementById('st-nowa').innerText = noWaCount;
        shadow.getElementById('st-err').innerText = errCount;

        shadow.getElementById('progress-pct').innerText = `${pct}% concluído (${doneCount}/${totalCount})`;
        shadow.getElementById('progress-fill').style.width = `${pct}%`;

        const badgeMonitor = shadow.getElementById('badge-monitor');
        if (totalCount > 0) {
            badgeMonitor.style.display = 'flex';
            badgeMonitor.textContent = totalCount > 999 ? '999+' : String(totalCount);
        } else {
            badgeMonitor.style.display = 'none';
        }

        const retryBtn = shadow.getElementById('btn-retry-errors');
        if (errCount > 0) {
            retryBtn.style.display = 'flex';
            retryBtn.textContent = errCount === 1
                ? 'Tentar novamente 1 contato com falha'
                : `Tentar novamente ${errCount} contatos com falha`;
        } else {
            retryBtn.style.display = 'none';
        }

        const mode = app.currentSpeedMode;
        const hasMedia = app.selectedMedias.length > 0;
        let avg = 10000;
        if (mode === 'turbo') avg = hasMedia ? 5000 : 1500;
        else if (mode === 'rapido') avg = hasMedia ? 8500 : 2500;
        else if (mode === 'normal') avg = hasMedia ? 20000 : 10000;
        else if (mode === 'seguro') avg = hasMedia ? 60000 : 45000;

        shadow.getElementById('dr-timer').innerText = formatTime(pendingCount * avg);
        updateStartButtonLabel();
        updateSheetsHeaderUI();
        renderMonitorList();
    }

    function formatTime(ms) {
        if (ms <= 0) return "00:00:00";
        const totalSec = Math.floor(ms / 1000);
        const seconds = totalSec % 60;
        const minutes = Math.floor(totalSec / 60) % 60;
        const hours = Math.floor(totalSec / 3600);
        return [hours, minutes, seconds].map(v => v.toString().padStart(2, '0')).join(':');
    }

    async function restoreSavedSession() {
        try {
            const raw = localStorage.getItem(STORAGE_KEY);
            if (!raw) {
                writeLog('Painel iniciado e pronto para uso.', 'blue', true);
                return;
            }
            const saved = JSON.parse(raw);
            if (!saved || typeof saved !== 'object') return;

            app.currentSpeedMode = saved.currentSpeedMode || 'normal';
            app.runSendsCount = saved.runSendsCount || 0;
            app.startTime = saved.startTime ? new Date(saved.startTime) : null;
            app.hasActiveSession = !!saved.hasActiveSession;

            if (saved.sheetsConfig) {
                app.sheetsConfig = {
                    enabled: !!saved.sheetsConfig.enabled,
                    webhookUrl: saved.sheetsConfig.webhookUrl || ''
                };
                shadow.getElementById('sheets-url-input').value = app.sheetsConfig.webhookUrl;
                shadow.getElementById('chk-sheets-enabled').checked = app.sheetsConfig.enabled;
            }

            if (typeof saved.rawImportText === 'string') {
                shadow.getElementById('dr-import').value = saved.rawImportText;
                updateImportLineCounter();
            }
            if (typeof saved.protectSent === 'boolean') {
                shadow.getElementById('chk-protect-sent').checked = saved.protectSent;
            }

            if (Array.isArray(saved.messages) && saved.messages.length > 0) {
                msgList.innerHTML = '';
                saved.messages.forEach(m => addMsgVariant(m, false));
            }

            if (Array.isArray(saved.logsHistory) && saved.logsHistory.length > 0) {
                app.logsHistory = saved.logsHistory;
                shadow.getElementById('dr-logs').innerHTML = '';
                app.logsHistory.forEach(entry => renderLogElement(entry));
            }

            let interruptedAtClick = 0;

            if (Array.isArray(saved.contacts)) {
                app.contacts = saved.contacts.map(c => {
                    if (c.status === 'EM_ENVIO') {
                        if (c.inFlightStage === 'post_trigger') {
                            interruptedAtClick++;
                            return {
                                ...c,
                                status: 'INTERROMPIDO',
                                inFlightStage: null,
                                updatedAt: new Date().toISOString(),
                                detail: 'Página atualizada durante o envio — verifique a conversa antes de reenviar',
                                sheetSynced: false
                            };
                        } else {
                            return {
                                ...c,
                                status: 'PENDENTE',
                                inFlightStage: null,
                                detail: ''
                            };
                        }
                    }
                    return c;
                });
            }

            const restoredFiles = await loadMediasFromIDB();
            if (restoredFiles.length > 0) {
                app.selectedMedias = restoredFiles;
                updateMediaUI();
            }

            applySpeedVisuals(app.currentSpeedMode);

            const hasRelevantData = app.contacts.length > 0 ||
                (Array.isArray(saved.messages) && saved.messages.some(m => m.trim().length > 0));

            if (hasRelevantData && app.hasActiveSession) {
                wrapper.className = 'ui-container state-sidebar';
                btnReturnPanel.style.display = 'inline-flex';

                if (app.contacts.length > 0) {
                    const sent = app.contacts.filter(c => c.status === 'ENVIADO').length;
                    const pend = app.contacts.filter(c => c.status === 'PENDENTE').length;
                    const nowa = app.contacts.filter(c => c.status === 'SEM WHATSAPP').length;

                    const banner = shadow.getElementById('recovery-banner');
                    const bannerText = shadow.getElementById('recovery-banner-text');
                    let extraNote = '';
                    if (interruptedAtClick > 0) {
                        extraNote = `<br><span style="color:var(--warning);">Atenção: ${interruptedAtClick} envio foi interrompido durante o recarregamento. Confira na aba Contatos antes de reenviar.</span>`;
                    }
                    bannerText.innerHTML = `<b>Sessão restaurada.</b> Progresso mantido: ${sent} enviados, ${nowa} sem WhatsApp e ${pend} pendentes.${extraNote}`;
                    banner.style.display = 'flex';
                    writeLog(`Sessão anterior restaurada (${sent} enviados, ${pend} pendentes).`, 'blue');
                }
            } else {
                writeLog('Painel pronto para operação.', 'blue', true);
            }

            syncStats();
            saveState();
        } catch (err) {
            writeLog('Painel iniciado.', 'info', true);
        }
    }

    tabs.forEach(btn => {
        btn.onclick = () => {
            tabs.forEach(b => b.classList.remove('active'));
            shadow.querySelectorAll('.tab-panel').forEach(c => c.classList.remove('active'));
            btn.classList.add('active');
            shadow.getElementById('tab-' + btn.dataset.tab).classList.add('active');
            if (btn.dataset.tab === 'monitor') renderMonitorList();
        };
    });

    headerSheetsPill.onclick = () => {
        shadow.querySelector('[data-tab="sheets"]').click();
    };

    shadow.getElementById('btn-close-recovery').onclick = () => {
        shadow.getElementById('recovery-banner').style.display = 'none';
    };

    shadow.getElementById('minimize-btn').onclick = () => {
        wrapper.className = 'ui-container state-hidden';
        setTimeout(() => { fab.style.display = 'flex'; }, 360);
    };

    fab.onclick = () => {
        fab.style.display = 'none';
        wrapper.className = 'ui-container state-sidebar';
    };

    speedCards.forEach(card => {
        card.onclick = () => {
            const mode = card.dataset.speed;
            const labels = { turbo: 'Turbo', rapido: 'Rápido', normal: 'Normal', seguro: 'Seguro' };
            app.hasActiveSession = true;
            btnReturnPanel.style.display = 'inline-flex';
            applySpeedVisuals(mode);
            writeLog(`Velocidade selecionada: ${labels[mode] || mode}.`, "info");
            syncStats();
            saveState();
            wrapper.className = 'ui-container state-sidebar';
        };
    });

    speedPill.onclick = () => {
        if (app.active) {
            app.active = false;
            releaseWakeLock();
            updateStartButtonLabel();
            writeLog("Envios pausados para alteração de velocidade.", "warning");
        }
        btnReturnPanel.style.display = 'inline-flex';
        wrapper.className = 'ui-container state-fullscreen';
    };

    btnReturnPanel.onclick = () => {
        wrapper.className = 'ui-container state-sidebar';
    };

    shadow.getElementById('close-dr').onclick = () => {
        customConfirm(
            "Fechar painel",
            "O painel será fechado, mas todo o progresso da campanha permanecerá salvo para quando você abri-lo novamente.",
            () => {
                app.active = false;
                saveState();
                releaseWakeLock();
                host.remove();
                fab.remove();
            }
        );
    };

    function isVisualMedia(file) {
        if (!file) return false;
        const name = file.name ? file.name.toLowerCase() : '';
        const ext = name.split('.').pop();
        const mediaExtensions = ['jpeg', 'jpg', 'png', 'gif', 'webp', 'tiff', 'raw', 'mp4', 'mov', 'mkv', 'avi', 'webm'];
        return mediaExtensions.includes(ext);
    }

    async function requestWakeLock() {
        if ('wakeLock' in navigator) {
            try {
                if (!app.wakeLock) app.wakeLock = await navigator.wakeLock.request('screen');
                shadow.getElementById('dr-anti-idle-badge').style.display = 'flex';
            } catch (err) {}
        }
    }

    function releaseWakeLock() {
        if (app.wakeLock) {
            app.wakeLock.release().then(() => {
                app.wakeLock = null;
                const badge = shadow.getElementById('dr-anti-idle-badge');
                if (badge) badge.style.display = 'none';
            }).catch(() => { app.wakeLock = null; });
        }
    }

    document.addEventListener('visibilitychange', async () => {
        if (document.visibilityState === 'visible' && app.active) await requestWakeLock();
    });

    const DELAY_CONFIG = {
        turbo:  { search_shortcut: 300,  paste_phone: 350,  after_search_enter: 650,  preview_open_cycle: 100, preview_close_cycle: 100, multi_media_interval: 600,  reset_wait: 400,  engine_loop_timeout: 200 },
        rapido: { search_shortcut: 600,  paste_phone: 650,  after_search_enter: 1200, preview_open_cycle: 150, preview_close_cycle: 150, multi_media_interval: 1200, reset_wait: 600,  engine_loop_timeout: 400 },
        normal: { search_shortcut: 1200, paste_phone: 1000, after_search_enter: 2500, preview_open_cycle: 200, preview_close_cycle: 250, multi_media_interval: 2000, reset_wait: 1000, engine_loop_timeout: 800 },
        seguro: { search_shortcut: 3000, paste_phone: 2500, after_search_enter: 5000, preview_open_cycle: 600, preview_close_cycle: 800, multi_media_interval: 6000, reset_wait: 3000, engine_loop_timeout: 2000 }
    };

    function getDelay(key) { return DELAY_CONFIG[app.currentSpeedMode][key]; }

    function dispatchKey(element, key, ctrl = false, alt = false, shift = false) {
        const keyCode = key === 'Enter' ? 13 : (key === 'Escape' ? 27 : key.charCodeAt(0));
        const eventProps = {
            key: key,
            keyCode: keyCode,
            which: keyCode,
            code: key === 'Enter' ? 'Enter' : (key === 'Escape' ? 'Escape' : 'Key' + key.toUpperCase()),
            ctrlKey: ctrl,
            altKey: alt,
            shiftKey: shift,
            bubbles: true,
            view: window
        };
        (element || document).dispatchEvent(new KeyboardEvent('keydown', eventProps));
        (element || document).dispatchEvent(new KeyboardEvent('keyup', eventProps));
    }

    function getSearchPanelContainer(searchInput) {
        if (!searchInput) return null;
        const knownContainer = searchInput.closest('[data-testid="drawer-left"], [data-testid="chatlist-panel"], div[role="dialog"], #side');
        if (knownContainer) return knownContainer;

        let node = searchInput.parentElement;
        for (let depth = 0; depth < 7 && node && node !== document.body; depth++) {
            if (node.offsetHeight > 260 && node.offsetWidth > 220) return node;
            node = node.parentElement;
        }
        return searchInput.parentElement;
    }

    async function inspectNoWhatsAppInSearch(searchInput) {
        const panel = getSearchPanelContainer(searchInput);
        if (!panel) return false;

        const loadingRegex = /procurando|buscando|searching|looking for/i;
        const noWaRegex = /nenhum resultado encontrado|não está no whatsapp|nao esta no whatsapp|nenhum contato, conversa ou mensagem|número de telefone.*inválido|no results found|not on whatsapp|no contacts, chats or messages/i;

        for (let waitCycle = 0; waitCycle < 12; waitCycle++) {
            if (!app.active) return false;
            const txt = panel.innerText || '';
            if (noWaRegex.test(txt)) return true;
            if (!loadingRegex.test(txt)) break;
            await wait(300);
        }

        const finalTxt = panel.innerText || '';
        return noWaRegex.test(finalTxt);
    }

    async function typeLikeHuman(targetElement, text, mode) {
        if (!targetElement) return;
        targetElement.focus();

        const isMediaModal = !!targetElement.closest('[role="dialog"], [data-testid="media-preview"], [class*="media-preview"], [data-testid="drawer-left"], [data-testid="popup-container"]');

        let initWaitMin = 100, initWaitMax = 200;
        if (mode === 'rapido') { initWaitMin = 200; initWaitMax = 400; }
        if (mode === 'normal') { initWaitMin = 500; initWaitMax = 1000; }
        if (mode === 'seguro') { initWaitMin = 2000; initWaitMax = 4000; }

        await randomWait(initWaitMin, initWaitMax);

        try {
            targetElement.focus();
            document.execCommand('selectAll', false, null);
            document.execCommand('delete', false, null);
        } catch (e) { targetElement.textContent = ''; }
        await wait(300);

        const speeds = {
            turbo:  { min: 2,  max: 10 },
            rapido: { min: 10, max: 25 },
            normal: { min: 20, max: 60 },
            seguro: { min: 80, max: 200 }
        };
        const currentSpeed = speeds[mode] || speeds.normal;
        const normalizedText = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');

        const chars = Array.from(normalizedText);
        for (const char of chars) {
            if (!app.active) break;

            if (char === '\n') {
                if (isMediaModal) {
                    dispatchKey(targetElement, 'Enter', false, false, true);
                    document.execCommand('insertLineBreak');
                } else {
                    const dt = new DataTransfer();
                    dt.setData('text/plain', '\n');
                    const pasteEvt = new ClipboardEvent('paste', { bubbles: true, cancelable: true, composed: true });
                    Object.defineProperty(pasteEvt, 'clipboardData', { value: dt, writable: false, configurable: true });
                    targetElement.dispatchEvent(pasteEvt);
                }
                await wait(Math.floor(Math.random() * 300) + 200);
            } else {
                document.execCommand('insertText', false, char);
            }

            targetElement.dispatchEvent(new Event('input', { bubbles: true, composed: true }));

            if (char !== '\n') await randomWait(currentSpeed.min, currentSpeed.max);
            if (mode !== 'turbo' && Math.random() < 0.05) await randomWait(currentSpeed.max * 2, currentSpeed.max * 5);
        }

        document.execCommand('insertText', false, ' ');
        targetElement.dispatchEvent(new Event('input', { bubbles: true, composed: true }));
        targetElement.dispatchEvent(new Event('change', { bubbles: true, composed: true }));

        try {
            targetElement.dispatchEvent(new KeyboardEvent('keydown', { key: ' ', bubbles: true, composed: true }));
            targetElement.dispatchEvent(new KeyboardEvent('keyup', { key: ' ', bubbles: true, composed: true }));
        } catch (e) {}

        await randomWait(initWaitMin, initWaitMax);
    }

    async function simulateMediaPaste(targetElement, file) {
        targetElement.focus();
        try {
            const range = document.createRange();
            range.selectNodeContents(targetElement);
            range.collapse(false);
            const sel = window.getSelection();
            sel.removeAllRanges();
            sel.addRange(range);
        } catch (e) {}

        await wait(app.currentSpeedMode === 'turbo' ? 300 : 500);
        const dataTransfer = new DataTransfer();
        dataTransfer.items.add(file);

        const pasteEvent = new ClipboardEvent('paste', { bubbles: true, cancelable: true, composed: true });
        Object.defineProperty(pasteEvent, 'clipboardData', { value: dataTransfer, writable: false, configurable: true });

        targetElement.dispatchEvent(pasteEvent);
        await wait(app.currentSpeedMode === 'turbo' ? 600 : 1000);
    }

    function findSendButton() {
        return document.querySelector('div[data-testid="send"]') ||
               document.querySelector('[data-icon="send"]')?.closest('div[role="button"]') ||
               document.querySelector('[data-icon="send"]') ||
               document.querySelector('[data-icon="send-light"]') ||
               document.querySelector('button[aria-label="Enviar"]') ||
               document.querySelector('span[data-icon="send"]') ||
               document.querySelector('[data-testid="compose-btn-send"]');
    }

    function isMediaPreviewOpen() {
        const dialog = document.querySelector('div[role="dialog"]') ||
                       document.querySelector('div[data-testid="media-preview"]') ||
                       document.querySelector('div[data-testid="drawer-left"]') ||
                       document.querySelector('div[data-testid="popup-container"]');
        if (dialog) {
            const hasSendBtn = dialog.querySelector('[data-testid="send"]') || dialog.querySelector('span[data-icon="send"]');
            const hasCaption = dialog.querySelector('div[contenteditable="true"]');
            if (hasSendBtn || hasCaption) return true;
        }
        return false;
    }

    function findCaptionField() {
        const byAria = document.querySelector('div[aria-placeholder*="legenda" i]') || document.querySelector('div[aria-placeholder*="caption" i]');
        if (byAria) return byAria;

        const byTestId = document.querySelector('div[data-testid="media-caption-input"] div[contenteditable="true"]') || document.querySelector('div[data-testid="media-caption-input"]');
        if (byTestId) return byTestId;

        const modal = document.querySelector('div[role="dialog"]') || document.querySelector('div[data-testid="drawer-left"]') || document.querySelector('div[data-testid="popup-container"]');
        if (modal) {
            const editables = modal.querySelectorAll('div[contenteditable="true"]');
            for (let i = 0; i < editables.length; i++) {
                if (editables[i].offsetWidth > 0 && editables[i].offsetHeight > 0) return editables[i];
            }
        }

        const active = document.activeElement;
        if (active && active.getAttribute('contenteditable') === 'true') {
            if (!active.closest('footer')) return active;
        }
        return null;
    }

    function findMediaSendButton() {
        const dialog = document.querySelector('div[role="dialog"]') || document.querySelector('div[data-testid="drawer-left"]') || document.querySelector('div[data-testid="popup-container"]');
        if (dialog) {
            const btn = dialog.querySelector('div[role="button"][aria-label*="Enviar"]') || dialog.querySelector('[data-testid="send"]') || dialog.querySelector('span[data-icon="send"]')?.closest('div[role="button"]');
            if (btn) return btn;
        }
        return findSendButton();
    }

    function clickElement(el) {
        if (!el) return false;
        try {
            el.focus();
            el.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, view: window }));
            el.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, cancelable: true, view: window }));
            el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true, view: window }));
            return true;
        } catch (e) { el.click(); return true; }
    }

    async function clickSendOrPressEnter(inputElement) {
        await wait(app.currentSpeedMode === 'turbo' ? 250 : 500);
        const sendBtn = findSendButton();
        if (sendBtn) { clickElement(sendBtn); return true; }
        else { dispatchKey(inputElement, 'Enter'); return false; }
    }

    async function executeSafePauseCountdown(seconds) {
        const timerClock = shadow.getElementById('dr-timer');
        const timerLabel = shadow.getElementById('timer-label');
        const originalLabelText = timerLabel.innerText;

        const color = app.currentSpeedMode === 'seguro' ? 'var(--purple)' : 'var(--warning)';
        timerLabel.innerText = "Intervalo de segurança:";
        timerLabel.style.color = color;

        for (let i = seconds; i > 0; i--) {
            if (!app.active) break;
            timerClock.innerText = formatTime(i * 1000);
            timerClock.style.color = color;
            await wait(1000);
        }

        timerLabel.innerText = originalLabelText;
        timerLabel.style.color = "";
        timerClock.style.color = "";
        syncStats();
    }

    async function engine() {
        if (!app.active) return;

        const blockBtn = Array.from(document.querySelectorAll('button, div[role="button"]')).find(el => {
            if (!(el.offsetWidth > 0 || el.offsetHeight > 0)) return false;
            const isInsideModal = el.closest('div[role="dialog"]') || el.closest('[class*="popup"]');
            if (!isInsideModal) return false;
            const txt = el.innerText ? el.innerText.toUpperCase().trim() : '';
            return txt === 'DESCARTAR' || txt === 'DISCARD' || txt === 'DELETAR' || txt === 'APAGAR' || txt === 'OK';
        });
        if (blockBtn) { blockBtn.click(); await wait(1200); }

        const next = app.contacts.find(c => c.status === 'PENDENTE');
        if (!next) {
            writeLog("Todos os envios pendentes foram concluídos.", "success");
            app.active = false;
            releaseWakeLock();
            app.runSendsCount = 0;
            syncStats();
            saveState();
            return;
        }

        next.status = 'EM_ENVIO';
        next.inFlightStage = 'pre_send';
        next.attempts = (next.attempts || 0) + 1;
        next.updatedAt = new Date().toISOString();
        saveState();
        renderMonitorList();

        try {
            if (document.querySelector('footer div[contenteditable="true"]')) {
                for (let esc = 0; esc < 2; esc++) {
                    document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 27, bubbles: true }));
                    document.body.dispatchEvent(new KeyboardEvent('keyup', { key: 'Escape', keyCode: 27, bubbles: true }));
                    await wait(250);
                }
            }

            writeLog(`Buscando contato: ${next.name} (${next.id})`);
            dispatchKey(document, 'n', true, true);
            await wait(getDelay('search_shortcut'));

            const searchInput = document.querySelector('div[contenteditable="true"][data-tab="3"]') ||
                                document.querySelector('div[contenteditable="true"].lexical-rich-text-input') ||
                                document.activeElement;
            if (!searchInput) throw new Error("Campo de busca não encontrado.");

            await typeLikeHuman(searchInput, next.id, app.currentSpeedMode);
            await wait(getDelay('paste_phone'));

            if (!app.active) {
                next.status = 'PENDENTE';
                next.inFlightStage = null;
                saveState();
                return;
            }

            const noWaBeforeEnter = await inspectNoWhatsAppInSearch(searchInput);
            if (noWaBeforeEnter) {
                const errNoWa = new Error("Número sem conta no WhatsApp");
                errNoWa.isNoWhatsApp = true;
                throw errNoWa;
            }

            dispatchKey(searchInput, 'Enter');
            await wait(getDelay('after_search_enter'));

            if (searchInput.isConnected && searchInput.offsetWidth > 0) {
                const noWaAfterEnter = await inspectNoWhatsAppInSearch(searchInput);
                if (noWaAfterEnter) {
                    const errNoWa = new Error("Número sem conta no WhatsApp");
                    errNoWa.isNoWhatsApp = true;
                    throw errNoWa;
                }
            }

            const searchStillTrappedInDrawer = searchInput.isConnected &&
                searchInput.offsetWidth > 0 &&
                !!searchInput.closest('[data-testid="drawer-left"]') &&
                (searchInput.textContent || '').trim().length > 0;

            if (searchStillTrappedInDrawer) {
                throw new Error("Não foi possível abrir a conversa.");
            }

            let chatInput = document.querySelector('footer div[contenteditable="true"]') ||
                            document.querySelector('div[contenteditable="true"][data-tab="10"]');
            if (!chatInput) {
                const finalNoWaCheck = await inspectNoWhatsAppInSearch(searchInput);
                if (finalNoWaCheck) {
                    const errNoWa = new Error("Número sem conta no WhatsApp");
                    errNoWa.isNoWhatsApp = true;
                    throw errNoWa;
                }
                throw new Error("Campo de mensagem da conversa não localizado.");
            }

            const textareas = Array.from(shadow.querySelectorAll('.dr-msg-input'));
            const validMessages = textareas.map(t => t.value).filter(v => v.trim() !== '');

            let rawMsg = '';
            if (validMessages.length > 0) {
                const randomIndex = Math.floor(Math.random() * validMessages.length);
                rawMsg = validMessages[randomIndex];
            }

            let msgFinal = rawMsg.replace(/:re:/gi, next.name);
            if (next.code) msgFinal = msgFinal.replace(/:codigo:/gi, next.code);

            const shouldSendMedia = app.selectedMedias && app.selectedMedias.length > 0;

            if (shouldSendMedia) {
                writeLog(`Enviando ${app.selectedMedias.length} arquivo(s) para ${next.name}...`);
                let captionPastedInPreview = false;
                const lastFile = app.selectedMedias[app.selectedMedias.length - 1];
                const lastFileIsVisual = isVisualMedia(lastFile);

                for (let i = 0; i < app.selectedMedias.length; i++) {
                    if (!app.active) break;
                    const file = app.selectedMedias[i];
                    const isLast = (i === app.selectedMedias.length - 1);

                    let pasteTarget = chatInput;
                    if (isMediaPreviewOpen()) pasteTarget = findCaptionField() || document.activeElement || chatInput;

                    pasteTarget.focus();
                    await simulateMediaPaste(pasteTarget, file);

                    let previewOpened = false;
                    for (let cycle = 0; cycle < 50; cycle++) {
                        if (!app.active) break;
                        if (isMediaPreviewOpen()) { previewOpened = true; break; }
                        await wait(getDelay('preview_open_cycle'));
                    }

                    if (!app.active) break;

                    if (isLast && msgFinal.trim().length > 0 && lastFileIsVisual) {
                        let captionField = null;
                        for (let attempt = 0; attempt < 45; attempt++) {
                            if (!app.active) break;
                            captionField = findCaptionField();
                            if (captionField) break;
                            await wait(app.currentSpeedMode === 'turbo' ? 150 : 300);
                        }

                        if (captionField) {
                            await wait(app.currentSpeedMode === 'turbo' ? 600 : (app.currentSpeedMode === 'rapido' ? 1000 : 2000));
                            clickElement(captionField);
                            await wait(app.currentSpeedMode === 'turbo' ? 250 : 500);
                            await typeLikeHuman(captionField, msgFinal, app.currentSpeedMode);
                            captionPastedInPreview = true;
                        }
                    }

                    next.inFlightStage = 'post_trigger';
                    saveState();

                    const mediaSendBtn = findMediaSendButton();
                    if (mediaSendBtn) clickElement(mediaSendBtn);
                    else dispatchKey(document.activeElement || document, 'Enter');

                    let previewClosed = false;
                    for (let cycle = 0; cycle < 45; cycle++) {
                        if (!app.active) break;
                        if (!isMediaPreviewOpen()) { previewClosed = true; break; }
                        await wait(getDelay('preview_close_cycle'));
                    }

                    if (!app.active) break;
                    if (previewClosed) writeLog(`Arquivo ${i + 1} de ${app.selectedMedias.length} enviado.`, "success");

                    await wait(getDelay('multi_media_interval'));
                }

                if (app.active && msgFinal.trim().length > 0 && !captionPastedInPreview) {
                    let freshChatInput = null;
                    for (let retry = 0; retry < 15; retry++) {
                        freshChatInput = document.querySelector('footer div[contenteditable="true"]') ||
                                         document.querySelector('div[contenteditable="true"][data-tab="10"]');
                        if (freshChatInput) break;
                        await wait(app.currentSpeedMode === 'turbo' ? 500 : 1000);
                    }

                    if (freshChatInput) {
                        await typeLikeHuman(freshChatInput, msgFinal, app.currentSpeedMode);
                        next.inFlightStage = 'post_trigger';
                        saveState();
                        await clickSendOrPressEnter(freshChatInput);
                    }
                }
                if (app.active) writeLog(`Envio concluído para ${next.name}.`, "success");
            } else {
                chatInput.focus();
                await typeLikeHuman(chatInput, msgFinal, app.currentSpeedMode);

                if (!app.active) {
                    next.status = 'PENDENTE';
                    next.inFlightStage = null;
                    saveState();
                    syncStats();
                    return;
                }

                next.inFlightStage = 'post_trigger';
                saveState();

                await clickSendOrPressEnter(chatInput);
                writeLog(`Mensagem enviada para ${next.name}.`, "success");
            }

            if (app.active) {
                const modeLabels = { turbo: 'Turbo', rapido: 'Rápido', normal: 'Normal', seguro: 'Seguro' };
                next.status = 'ENVIADO';
                next.inFlightStage = null;
                next.updatedAt = new Date().toISOString();
                next.detail = `Modo ${modeLabels[app.currentSpeedMode] || app.currentSpeedMode}`;
                app.runSendsCount++;

                queueSheetsSync(next);
                syncStats();

                for (let esc = 0; esc < 3; esc++) {
                    document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 27, bubbles: true }));
                    document.body.dispatchEvent(new KeyboardEvent('keyup', { key: 'Escape', keyCode: 27, bubbles: true }));
                    await wait(350);
                }

                if (app.currentSpeedMode === 'seguro') {
                    const randomBasePause = Math.floor(Math.random() * (40 - 20 + 1) + 20);
                    writeLog(`Aguardando intervalo de segurança de ${randomBasePause}s.`, "blue");
                    await executeSafePauseCountdown(randomBasePause);

                    if (app.active && app.runSendsCount % 4 === 0) {
                        const bigPause = Math.floor(Math.random() * (120 - 60 + 1) + 60);
                        writeLog(`Aguardando pausa estendida de segurança (${bigPause}s).`, "blue");
                        await executeSafePauseCountdown(bigPause);
                    }
                    if (app.active) setTimeout(engine, 100);
                } else {
                    await wait(getDelay('reset_wait'));
                    if (app.active) setTimeout(engine, getDelay('engine_loop_timeout'));
                }
            } else {
                if (next.status === 'EM_ENVIO') {
                    next.status = next.inFlightStage === 'post_trigger' ? 'ENVIADO' : 'PENDENTE';
                    next.inFlightStage = null;
                    saveState();
                    syncStats();
                }
            }

        } catch (e) {
            next.inFlightStage = null;
            next.updatedAt = new Date().toISOString();

            if (e && e.isNoWhatsApp) {
                next.status = 'SEM WHATSAPP';
                next.detail = 'Número não possui WhatsApp';
                writeLog(`Número sem WhatsApp: ${next.name} (${next.id}).`, "warning");

                queueSheetsSync(next);
                syncStats();

                for (let esc = 0; esc < 2; esc++) {
                    document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 27, bubbles: true }));
                    document.body.dispatchEvent(new KeyboardEvent('keyup', { key: 'Escape', keyCode: 27, bubbles: true }));
                    await wait(300);
                }

                await wait(getDelay('reset_wait'));
                if (app.active) setTimeout(engine, getDelay('engine_loop_timeout'));
            } else {
                next.status = 'ERRO';
                next.detail = (e && e.message) ? e.message : 'Não foi possível concluir o envio';
                writeLog(`Falha no envio para ${next.id}: ${next.detail}`, "error");

                queueSheetsSync(next);
                syncStats();

                for (let esc = 0; esc < 2; esc++) {
                    document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', keyCode: 27, bubbles: true }));
                    document.body.dispatchEvent(new KeyboardEvent('keyup', { key: 'Escape', keyCode: 27, bubbles: true }));
                    await wait(400);
                }

                const errorCooldown = Math.floor(Math.random() * (6000 - 2500 + 1) + 2500);
                await wait(errorCooldown);
                if (app.active) setTimeout(engine, getDelay('engine_loop_timeout'));
            }
        }
    }

    shadow.getElementById('dr-img-input').onchange = async (e) => {
        const files = Array.from(e.target.files);
        if (files.length > 0) {
            app.selectedMedias = [...app.selectedMedias, ...files];
            updateMediaUI();
            await saveMediasToIDB(app.selectedMedias);
            writeLog(`${files.length} arquivo(s) adicionado(s) para envio.`);
            syncStats();
        }
        e.target.value = "";
    };

    shadow.getElementById('btn-clear-img').onclick = async () => {
        app.selectedMedias = [];
        shadow.getElementById('dr-img-input').value = "";
        await clearMediasFromIDB();
        updateMediaUI();
        writeLog('Arquivos anexados removidos.');
        syncStats();
    };

    shadow.getElementById('dr-import').addEventListener('input', () => {
        updateImportLineCounter();
        scheduleSaveState();
    });
    shadow.getElementById('chk-protect-sent').addEventListener('change', saveState);

    shadow.getElementById('dr-save').onclick = () => {
        const text = shadow.getElementById('dr-import').value;
        const lines = text.split('\n').filter(l => l.trim().length > 0);
        const protectExisting = shadow.getElementById('chk-protect-sent').checked;

        const parsedContacts = lines.map(line => {
            const parts = line.split(/[\s,|\t;]+/);
            let phone = '';
            let code = '';
            let nameParts = [];

            parts.forEach(part => {
                const cleanPart = part.trim();
                if (!cleanPart) return;
                if (/^\d{8,15}$/.test(cleanPart) && !phone) phone = cleanPart;
                else if (/^\d{1,7}$/.test(cleanPart) && !code) code = cleanPart;
                else nameParts.push(cleanPart);
            });

            if (!phone && code) { phone = code; code = ''; }
            const name = nameParts.length > 0 ? nameParts.join(' ') : 'Cliente';
            return {
                id: phone,
                name: name,
                code: code,
                status: 'PENDENTE',
                updatedAt: null,
                attempts: 0,
                detail: '',
                sheetSynced: false
            };
        }).filter(c => c.id.length > 0);

        if (parsedContacts.length === 0) {
            return customAlert("Nenhum contato válido", "Informe ao menos um número de telefone válido na lista de contatos.");
        }

        const seenInPaste = new Set();
        const uniqueParsed = parsedContacts.filter(c => {
            if (seenInPaste.has(c.id)) return false;
            seenInPaste.add(c.id);
            return true;
        });

        if (protectExisting && app.contacts.length > 0) {
            const existingMap = new Map(app.contacts.map(c => [c.id, c]));
            let addedCount = 0;
            let protectedCount = 0;

            uniqueParsed.forEach(newContact => {
                if (existingMap.has(newContact.id)) {
                    const old = existingMap.get(newContact.id);
                    if (old.name === 'Cliente' && newContact.name !== 'Cliente') old.name = newContact.name;
                    if (!old.code && newContact.code) old.code = newContact.code;
                    if (old.status !== 'PENDENTE') protectedCount++;
                } else {
                    existingMap.set(newContact.id, newContact);
                    addedCount++;
                }
            });

            app.contacts = Array.from(existingMap.values());
            writeLog(`Lista atualizada: ${addedCount} novos contatos adicionados e ${protectedCount} registros mantidos.`, 'success');
        } else {
            app.contacts = uniqueParsed;
            app.runSendsCount = 0;
            writeLog(`Lista carregada com ${app.contacts.length} contatos.`, 'success');
        }

        app.hasActiveSession = true;
        saveState();
        syncStats();
        shadow.querySelector('[data-tab="disparo"]').click();
    };

    shadow.getElementById('dr-start').onclick = () => {
        if (app.contacts.length === 0) {
            return customAlert("Lista vazia", "Adicione os contatos na aba Lista antes de iniciar os envios.");
        }

        if (!app.active) {
            const pendingCount = app.contacts.filter(c => c.status === 'PENDENTE').length;
            if (pendingCount === 0) {
                return customAlert("Envios concluídos", "Todos os contatos pendentes já foram processados. Consulte a aba Contatos caso deseje reenviar falhas.");
            }
            const hasValidText = Array.from(shadow.querySelectorAll('.dr-msg-input')).some(t => t.value.trim().length > 0);
            const hasFiles = app.selectedMedias.length > 0;
            if (!hasValidText && !hasFiles) {
                return customAlert("Conteúdo vazio", "Digite uma mensagem ou selecione ao menos um arquivo antes de iniciar os envios.");
            }
        }

        app.active = !app.active;

        if (app.active) {
            if (!app.startTime) app.startTime = new Date();
            app.hasActiveSession = true;

            if (app.sheetsConfig.enabled && app.sheetsConfig.webhookUrl && (!app.bridgeWin || app.bridgeWin.closed)) {
                openOrAttachSheetsBridge(false);
                window.focus();
            }

            updateStartButtonLabel();
            saveState();
            requestWakeLock();
            engine();
        } else {
            updateStartButtonLabel();
            saveState();
            releaseWakeLock();
            writeLog("Envios pausados. O progresso atual foi salvo.", "warning");
        }
    };

    function requeueFailedContacts() {
        const failed = app.contacts.filter(c => c.status === 'ERRO' || c.status === 'INTERROMPIDO');
        if (failed.length === 0) {
            return customAlert("Nenhuma falha registrada", "Não existem contatos com falha ou interrompidos no momento.");
        }
        customConfirm(
            "Reenviar contatos com falha",
            `Deseja colocar ${failed.length} contato(s) novamente na fila de envio? Os contatos já enviados e os números sem WhatsApp não serão alterados.`,
            () => {
                failed.forEach(c => {
                    c.status = 'PENDENTE';
                    c.detail = 'Aguardando nova tentativa';
                    c.updatedAt = new Date().toISOString();
                    c.sheetSynced = false;
                });
                saveState();
                syncStats();
                scheduleSheetsFlush(400);
                writeLog(`${failed.length} contato(s) recolocado(s) na fila de envio.`, 'blue');
            }
        );
    }

    shadow.getElementById('btn-retry-errors').onclick = requeueFailedContacts;
    shadow.getElementById('btn-requeue-failed').onclick = requeueFailedContacts;

    shadow.getElementById('monitor-search').addEventListener('input', (e) => {
        app.monitorQuery = e.target.value;
        renderMonitorList();
    });

    shadow.querySelectorAll('#monitor-filters .filter-pill').forEach(pill => {
        pill.onclick = () => {
            app.monitorFilter = pill.dataset.filter;
            renderMonitorList();
        };
    });

    shadow.getElementById('btn-copy-filtered').onclick = async () => {
        const filter = app.monitorFilter;
        const q = (app.monitorQuery || '').toLowerCase().trim();
        const filtered = app.contacts.filter(c => {
            if (filter === 'PENDENTE' && c.status !== 'PENDENTE' && c.status !== 'EM_ENVIO') return false;
            if (filter === 'ENVIADO' && c.status !== 'ENVIADO') return false;
            if (filter === 'SEM WHATSAPP' && c.status !== 'SEM WHATSAPP') return false;
            if (filter === 'FALHAS' && c.status !== 'ERRO' && c.status !== 'INTERROMPIDO') return false;
            if (q && !`${c.name} ${c.id} ${c.code || ''} ${STATUS_LABELS[c.status] || c.status}`.toLowerCase().includes(q)) return false;
            return true;
        });

        if (filtered.length === 0) return customAlert("Lista vazia", "Não há contatos no filtro selecionado para copiar.");
        const textOut = filtered.map(c => `${c.id}\t${c.name}\t${c.code || ''}\t${STATUS_LABELS[c.status] || c.status}`).join('\n');
        try {
            await navigator.clipboard.writeText(textOut);
            customAlert("Lista copiada", `${filtered.length} contato(s) copiados para a área de transferência.`);
        } catch (err) {
            customAlert("Não foi possível copiar", "Utilize a opção de baixar relatório em planilha na aba Registros.");
        }
    };

    shadow.getElementById('btn-open-tutorial').onclick = openSheetsScriptModal;

    shadow.getElementById('sheets-url-input').addEventListener('input', (e) => {
        app.sheetsConfig.webhookUrl = e.target.value.trim();
        scheduleSaveState();
        updateSheetsHeaderUI();
    });

    shadow.getElementById('chk-sheets-enabled').addEventListener('change', (e) => {
        app.sheetsConfig.enabled = e.target.checked;
        saveState();
        updateSheetsHeaderUI();
        if (app.sheetsConfig.enabled && app.sheetsConfig.webhookUrl) {
            openOrAttachSheetsBridge(true);
        }
    });

    shadow.getElementById('btn-connect-bridge').onclick = () => {
        app.sheetsConfig.webhookUrl = shadow.getElementById('sheets-url-input').value.trim();
        if (!app.sheetsConfig.webhookUrl) {
            return customAlert("Endereço necessário", "Informe o endereço de integração da sua Planilha Google antes de conectar.");
        }
        app.sheetsConfig.enabled = true;
        shadow.getElementById('chk-sheets-enabled').checked = true;
        saveState();
        openOrAttachSheetsBridge(true);
    };

    shadow.getElementById('btn-sync-all-sheets').onclick = () => {
        if (app.contacts.length === 0) return customAlert("Lista vazia", "Não há contatos carregados para enviar à planilha.");
        app.sheetsConfig.webhookUrl = shadow.getElementById('sheets-url-input').value.trim();
        if (!app.sheetsConfig.webhookUrl) return customAlert("Endereço necessário", "Informe o endereço de integração da Planilha Google primeiro.");

        app.sheetsConfig.enabled = true;
        shadow.getElementById('chk-sheets-enabled').checked = true;
        app.contacts.forEach(c => { c.sheetSynced = false; });
        saveState();

        if (!app.bridgeWin || app.bridgeWin.closed) {
            openOrAttachSheetsBridge(false);
        }
        writeLog(`Enviando ${app.contacts.length} registros para a Planilha Google...`, 'blue');
        scheduleSheetsFlush(300);
    };

    shadow.getElementById('btn-export-json').onclick = () => {
        saveState();
        const raw = localStorage.getItem(STORAGE_KEY) || '{}';
        const blob = new Blob([raw], { type: 'application/json;charset=utf-8;' });
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = `DisparAI_Campanha_${new Date().toISOString().slice(0, 19).replace(/[:T]/g, '-')}.json`;
        a.click();
        writeLog('Cópia de segurança salva no computador.', 'success');
    };

    shadow.getElementById('input-import-json').onchange = (e) => {
        const file = e.target.files[0];
        if (!file) return;
        const reader = new FileReader();
        reader.onload = async (ev) => {
            try {
                const parsed = JSON.parse(ev.target.result);
                if (!parsed || !Array.isArray(parsed.contacts)) {
                    return customAlert('Arquivo inválido', 'O arquivo selecionado não corresponde a uma cópia válida do DisparAI.');
                }
                localStorage.setItem(STORAGE_KEY, JSON.stringify(parsed));
                await restoreSavedSession();
                customAlert('Cópia carregada', `Campanha restaurada com ${app.contacts.length} contatos.`);
            } catch (err) {
                customAlert('Falha ao abrir arquivo', 'Não foi possível ler o arquivo selecionado.');
            }
        };
        reader.readAsText(file);
        e.target.value = '';
    };

    shadow.getElementById('dr-reset').onclick = () => {
        customConfirm(
            "Iniciar nova campanha",
            "Todos os contatos, mensagens, arquivos anexados e registros da campanha atual serão apagados para iniciar um novo envio. Deseja continuar?",
            async () => {
                app.active = false;
                app.hasActiveSession = false;
                app.contacts = [];
                app.selectedMedias = [];
                app.runSendsCount = 0;
                app.startTime = null;
                app.logsHistory = [];

                localStorage.removeItem(STORAGE_KEY);
                await clearMediasFromIDB();

                shadow.getElementById('dr-import').value = "";
                updateImportLineCounter();
                shadow.getElementById('dr-img-input').value = "";
                shadow.getElementById('dr-logs').innerHTML = "";
                shadow.getElementById('recovery-banner').style.display = 'none';

                msgList.innerHTML = '';
                addMsgVariant('', false);

                updateMediaUI();
                releaseWakeLock();
                writeLog("Dados limpos. Pronto para iniciar uma nova campanha.", "blue");
                syncStats();
            }
        );
    };

    shadow.getElementById('dr-exp').onclick = () => {
        if (app.contacts.length === 0) return customAlert("Sem registros", "Não há contatos na campanha atual para gerar o relatório.");

        const now = new Date();
        const startTimeStr = app.startTime ? formatDateTimeBR(app.startTime) : formatDateTimeBR(now);
        const endTimeStr = formatDateTimeBR(now);
        const durMs = app.startTime ? (now - new Date(app.startTime)) : 0;
        const durMins = Math.max(0, Math.floor(durMs / 60000));

        const sentCount = app.contacts.filter(c => c.status === 'ENVIADO').length;
        const noWaCount = app.contacts.filter(c => c.status === 'SEM WHATSAPP').length;
        const errCount = app.contacts.filter(c => c.status === 'ERRO' || c.status === 'INTERROMPIDO').length;
        const pendCount = app.contacts.filter(c => c.status === 'PENDENTE' || c.status === 'EM_ENVIO').length;

        const escapeCsv = (val) => `"${String(val ?? '').replace(/"/g, '""')}"`;

        let csv = '\uFEFF';
        csv += `Relatório de Envios DisparAI — ${endTimeStr}\n`;
        csv += `Início:,${escapeCsv(startTimeStr)}\n`;
        csv += `Emissão do relatório:,${escapeCsv(endTimeStr)}\n`;
        csv += `Duração:,${escapeCsv(durMins + ' minutos')}\n`;
        csv += `Resumo:,Enviados: ${sentCount} | Sem WhatsApp: ${noWaCount} | Com falha: ${errCount} | Pendentes: ${pendCount}\n\n`;
        csv += "Telefone,Nome,Codigo,Status,Ultima_Atualizacao,Tentativas,Observacao\n";

        csv += app.contacts.map(c => [
            escapeCsv(c.id),
            escapeCsv(c.name),
            escapeCsv(c.code || ''),
            escapeCsv(STATUS_LABELS[c.status] || c.status),
            escapeCsv(c.updatedAt ? formatDateTimeBR(c.updatedAt) : ''),
            escapeCsv(c.attempts || 0),
            escapeCsv(c.detail || '')
        ].join(',')).join('\n');

        const fileName = `DisparAI_Relatorio_${endTimeStr.replace(/[\/ :]/g, '-')}.csv`;
        const a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
        a.download = fileName;
        a.click();
        writeLog("Relatório exportado em CSV.", "success");
    };

    restoreSavedSession();
})();
