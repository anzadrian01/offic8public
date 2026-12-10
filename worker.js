import { readWorkbook, buildReport, withInsights, renderReportPdf, suggestOptions, workbookText } from "./report-engine.js";
import { collectCommunityNews, collectBreakingNews, getCommunityNews } from "./community-news.js";
const OFFIC8_INDEX_HTML = "<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\"><title>AI Multiverse Office</title>\n<style>\n:root{--bg:#f3f5f8;--fg:#18222e;--card:#fff;--line:#d5dce5;--acc:#1f8f8a;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px);padding-left:env(safe-area-inset-left,0px);padding-right:env(safe-area-inset-right,0px)}\n@media (prefers-color-scheme:dark){:root:not([data-theme=light]){--bg:#0e151d;--fg:#dbe6f0;--card:#16212c;--line:#273545}}\nhtml{height:100dvh;scroll-padding-top:env(safe-area-inset-top,0px)}*{box-sizing:border-box}\nbody{margin:0;height:100%;display:flex;flex-direction:column;background:var(--bg);color:var(--fg);font:14px system-ui,sans-serif;overflow:hidden}\n#chips{display:none;gap:6px;padding:6px 8px;overflow-x:auto;flex:none;align-items:center;border-bottom:1px solid var(--line);scrollbar-width:none}\n#chips::-webkit-scrollbar{display:none}\n#chips button{flex:none;background:var(--card);color:var(--fg);border:1px solid var(--line);border-radius:999px;padding:7px 12px;font-size:13px}\n#chips label{flex:none;font-size:12px;margin-left:auto;white-space:nowrap}#chips .m{flex:none;font-size:12px;opacity:.7}\nmain{flex:1;min-height:0;position:relative}\n#office{position:absolute;inset:0;overflow:hidden}canvas{position:absolute;inset:0;touch-action:none;user-select:none;-webkit-user-select:none;display:block}\n#post,#inbox{position:absolute;inset:0;overflow:auto;padding:12px}\n#viewControls{position:absolute;z-index:4;right:16px;bottom:16px;display:flex;gap:6px;padding:5px;border:1px solid var(--line);border-radius:14px;background:var(--card);box-shadow:0 3px 12px #0003}#viewControls button{width:42px;height:40px;border:0;border-radius:9px;background:var(--bg);color:var(--fg);font-size:22px;font-weight:700;cursor:pointer}#viewControls button:active{background:color-mix(in srgb,var(--acc) 20%,var(--bg))}canvas{cursor:grab}canvas:active{cursor:grabbing}#hint{position:absolute;top:8px;left:50%;transform:translateX(-50%);background:var(--card);border:1px solid var(--line);border-radius:999px;padding:6px 12px;font-size:12px;opacity:.92;animation:f 1s 6s forwards;pointer-events:none;white-space:nowrap}\n@keyframes f{to{opacity:0}}\n#side{position:absolute;top:12px;bottom:12px;right:12px;width:min(390px,42vw);max-height:none;overflow:auto;background:rgba(18,27,36,.48);backdrop-filter:blur(7px);-webkit-backdrop-filter:blur(7px);border:1px solid rgba(220,235,245,.24);border-radius:14px;padding:12px;color:#f2f6fa;transform:translateX(115%);transition:transform .25s;z-index:5;box-shadow:0 6px 24px rgba(0,0,0,.25)}\n#side:not(.open){visibility:hidden}#side.open{transform:none}\n#side h3{margin:0 0 2px}#side small{opacity:.75;display:block;margin-bottom:8px}#x{float:right;border:0;background:var(--bg);color:var(--fg);border-radius:50%;width:30px;height:30px;font-size:14px}\n#log{max-height:26vh;overflow:auto;margin:8px 0}#agentChat{display:flex;flex-direction:column;min-height:190px;margin-top:12px;border-top:1px solid var(--line);padding-top:10px}#agentChatHead{font-size:12px;font-weight:700;margin-bottom:6px}#agentTranscript{overflow:auto;min-height:100px;max-height:38vh;flex:1;font-size:12px}#agentTranscript p{margin:4px 0;padding:7px 8px;background:rgba(255,255,255,.10);border-radius:8px;overflow-wrap:anywhere}#agentTranscript p.me{background:color-mix(in srgb,var(--acc) 18%,transparent)}#agentComposer{display:flex;gap:6px;margin-top:8px}#agentComposer input{min-width:0;flex:1;padding:10px;border:1px solid var(--line);border-radius:9px;background:var(--bg);color:var(--fg)}#agentComposer button{padding:8px 12px;border:1px solid var(--line);border-radius:9px;background:var(--acc);color:white}#log p{margin:4px 0;padding:6px 8px;border-radius:8px;background:var(--bg)}#log p.me{background:color-mix(in srgb,var(--acc) 18%,transparent)}\ninput[type=text],#msg{width:100%;padding:10px;border:1px solid var(--line);border-radius:10px;background:var(--bg);color:var(--fg);font-size:16px}\n.row{display:flex;gap:6px;margin-top:6px}.row button{flex:1;padding:10px;border-radius:10px;border:1px solid var(--line);background:var(--card);color:var(--fg)}\n.item{border:1px solid var(--line);border-radius:10px;padding:10px;margin:6px 0;background:var(--card)}\nnav{display:none;flex:none;border-top:1px solid var(--line);background:var(--card)}\nnav button{flex:1;padding:12px 4px;border:0;background:none;color:var(--fg);font-size:13px}nav button.on{color:var(--acc);font-weight:700;box-shadow:inset 0 2px 0 var(--acc)}\n#ovbtn{display:none}\n#gear{position:absolute;top:16px;right:16px;z-index:30;width:auto;min-width:112px;height:44px;border-radius:12px;border:1px solid var(--line);background:var(--card);color:var(--fg);font-size:14px;font-weight:700;box-shadow:0 2px 8px rgba(0,0,0,.2)}#gear.on{border-color:var(--acc);color:var(--acc)}\n#tools{position:absolute;left:8px;right:8px;bottom:8px;background:var(--card);border:1px solid var(--line);border-radius:14px;padding:8px;z-index:6;max-height:46%;overflow:auto;box-shadow:0 6px 24px rgba(0,0,0,.25)}\n#tools[hidden],.tl[hidden]{display:none}.tl{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:6px;align-items:center}\n.tl button{padding:7px 10px;border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--fg);font-size:12px}.tl button.on{border-color:var(--acc);color:var(--acc);font-weight:700}\n#tmsg{font-size:12px;opacity:.8}#tio{width:100%;font:11px monospace;background:var(--bg);color:var(--fg);border:1px solid var(--line);border-radius:8px;margin-top:6px}\n#settings{position:absolute;inset:0;overflow:auto;overscroll-behavior:contain;-webkit-overflow-scrolling:touch;touch-action:pan-y;padding:12px 12px calc(28px + env(safe-area-inset-bottom));background:var(--bg);z-index:20}\n#settings[hidden]{display:none}\n.settings-topbar{position:sticky;top:0;z-index:3;display:flex;align-items:center;justify-content:space-between;gap:12px;margin:0 auto 10px;padding:8px 0;background:var(--bg);max-width:980px}.settings-topbar h2{font-size:18px;margin:0}.settings-topbar button{padding:9px 13px;border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--fg);font-weight:700}.settings-tabs{display:flex;gap:6px;overflow-x:auto;border-bottom:1px solid var(--line);padding-bottom:8px;margin-bottom:12px}\n.settings-tabs button{white-space:nowrap;padding:9px 12px;border:1px solid var(--line);border-radius:10px;background:var(--card);color:var(--fg)}\n.settings-tabs button.on{border-color:var(--acc);color:var(--acc);font-weight:700}\n.settings-panel{max-width:980px;min-height:100%;margin:0 auto;padding-bottom:24px}\n.settings-card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:14px;margin-bottom:10px}\n.settings-card h2,.settings-card h3{margin:0 0 6px}\n.settings-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:10px}\n.settings-field{display:flex;flex-direction:column;gap:5px}\n.settings-field input,.settings-field textarea,.settings-field select{width:100%;padding:9px;border:1px solid var(--line);border-radius:9px;background:var(--bg);color:var(--fg);font:inherit}\n.settings-field textarea{min-height:110px;resize:vertical}\n.agent-card{border:1px solid var(--line);border-radius:12px;padding:12px;background:var(--bg)}\n.agent-head{display:flex;justify-content:space-between;gap:10px;align-items:flex-start}\n.agent-actions{display:flex;gap:6px;flex-wrap:wrap;margin-top:10px}\n.agent-actions button{padding:7px 10px;border:1px solid var(--line);border-radius:9px;background:var(--card);color:var(--fg)}\n.agent-actions button.primary{border-color:var(--acc);color:var(--acc)}\n#spriteActionList .agent-card{min-width:0}#spriteMsg{font-size:12px;opacity:.8;min-height:18px}.sprite-thumb{width:100%;height:72px;object-fit:contain;background:var(--bg);border:1px dashed var(--line);border-radius:8px;margin-top:8px}.badge{font-size:11px;padding:4px 7px;border-radius:999px;border:1px solid var(--line);white-space:nowrap}\n@media(max-width:700px){#viewControls{right:10px;bottom:10px}#viewControls button{width:40px;height:38px}}@media (orientation:landscape) and (max-height:600px){\n body{flex-direction:row}\n nav{order:-1;flex-direction:column;width:64px;border-top:0;border-right:1px solid var(--line);justify-content:center}\n nav button{flex:none;padding:14px 2px;font-size:11px}nav button.on{box-shadow:inset 3px 0 0 var(--acc)}#ovbtn{display:block}\n #chips{display:none}#side,#tools{left:auto;width:340px;max-height:calc(100% - 16px)}#hint{display:none}}\n #worldchat{position:absolute;z-index:4;left:12px;top:12px;bottom:12px;width:310px;max-width:32vw;background:rgba(18,27,36,.46);backdrop-filter:blur(7px);-webkit-backdrop-filter:blur(7px);border:1px solid rgba(220,235,245,.24);border-radius:14px;box-shadow:0 5px 22px #0003;display:flex;flex-direction:column;overflow:hidden;color:#f2f6fa}#wcDetail{display:none!important}#wcHead{padding:12px;border-bottom:1px solid rgba(220,235,245,.2);background:rgba(255,255,255,.05)}#wcHead h3{margin:0 0 8px;font-size:15px}#wcControls{display:flex;gap:6px}#wcControls select{min-width:0;flex:1;background:var(--bg);color:var(--fg);border:1px solid var(--line);border-radius:8px;padding:7px}#wcControls button,#wcStart{border:1px solid var(--line);background:var(--bg);color:var(--fg);border-radius:8px;padding:7px 10px}#wcThreads{overflow:auto;padding:8px;flex:1} .wc-thread{padding:10px;border:1px solid rgba(220,235,245,.2);border-radius:10px;margin-bottom:7px;cursor:pointer;background:rgba(255,255,255,.09)}.wc-thread.active{border-color:var(--acc);background:color-mix(in srgb,var(--acc) 10%,var(--card))}.wc-thread b{display:block;font-size:12px}.wc-thread small{opacity:.7;font-size:11px}.wc-thread p{margin:5px 0 0;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}#wcDetail{border-top:1px solid var(--line);padding:10px;display:flex;flex-direction:column;gap:7px;min-height:180px;max-height:48%}#wcTranscript{overflow:auto;min-height:65px;flex:1;font-size:12px}#wcTranscript p{margin:4px 0;padding:6px 8px;background:var(--bg);border-radius:8px}#wcTranscript p.me{background:color-mix(in srgb,var(--acc) 18%,var(--bg))}#wcComposer{display:flex;gap:5px}#wcComposer input{min-width:0;flex:1;padding:8px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg)}#wcComposer button{border:0;border-radius:8px;background:var(--acc);color:white;padding:8px 12px}@media(max-width:700px){#worldchat{width:270px;max-width:80vw;max-height:75%;bottom:auto;height:72%}#side{left:auto;right:12px;top:auto;bottom:12px;width:min(390px,calc(100vw - 24px));max-height:72%;transform:translateY(115%)}#side.open{transform:none}}@media(orientation:landscape) and (max-height:600px){#worldchat{left:72px;width:290px;max-width:34vw}}.skill-toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap}.skill-toolbar button{padding:8px 12px;border:1px solid var(--acc);border-radius:9px;background:var(--card);color:var(--acc);font-weight:700}.skill-toolbar span{font-size:12px;opacity:.75}.skill-card h4{margin:14px 0 5px}.skill-card ol,.skill-card ul{padding-left:22px;line-height:1.55}.skill-card li{margin:4px 0}.skill-card .agent-head a{font-size:12px}.skill-assign{margin-top:14px;padding-top:10px;border-top:1px solid var(--line)}.skill-agent-options{display:flex;flex-wrap:wrap;gap:7px;margin-top:8px}.skill-agent{display:flex;gap:5px;align-items:center;border:1px solid var(--line);border-radius:8px;padding:6px 9px;font-size:12px}.skill-agent input{accent-color:var(--acc)}\n.api-category{border:1px solid var(--line);border-radius:12px;padding:12px;margin:12px 0;background:var(--bg)}.api-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:8px}.api-grid label{display:flex;flex-direction:column;gap:4px;font-size:12px}.api-grid input,.api-grid select{min-width:0;width:100%;padding:9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--fg);font:inherit}.api-entry{border:1px solid var(--line);border-radius:10px;padding:10px;margin:7px 0;background:var(--card)}.api-entry-head{display:flex;justify-content:space-between;gap:8px;align-items:center}.api-status{font-size:12px;min-height:18px;margin-top:6px}.api-entry button,.api-add{padding:7px 10px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg)}.api-add{margin-top:8px;border-color:var(--acc);color:var(--acc)}.api-form{display:grid;gap:8px;margin-top:10px;padding:10px;border:1px dashed var(--line);border-radius:10px}.api-auth{border:1px solid var(--line);border-radius:12px;padding:14px;max-width:520px;background:var(--bg)}.api-auth form{display:grid;gap:10px}.api-auth label{display:grid;gap:5px;font-size:12px}.api-auth input{padding:10px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--fg)}.api-auth button{padding:9px 12px;border:1px solid var(--acc);border-radius:8px;background:var(--card);color:var(--acc)}.api-hint{font-size:12px;opacity:.75}.api-password-field{position:relative;width:100%}.api-password-field input{box-sizing:border-box;width:100%;padding-right:42px!important}.api-password-field .api-password-toggle{position:absolute;right:7px;top:50%;transform:translateY(-50%);width:30px;height:30px;padding:4px;border:0;background:transparent;color:var(--muted,var(--fg));display:grid;place-items:center;cursor:pointer}.api-password-toggle svg{width:19px;height:19px;display:block}.api-auth label{display:grid;gap:5px}.api-extra{border-top:1px solid var(--line);padding-top:8px;margin-top:4px}.api-extra label{display:flex;flex-direction:column;gap:4px;font-size:12px}.api-extra input,.api-extra select,.api-extra textarea{padding:9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--fg);font:inherit}.api-checks{display:flex;gap:12px;flex-wrap:wrap}.api-checks label{display:flex;align-items:center;gap:5px}.api-webhook{font-size:11px;overflow-wrap:anywhere}\n#wcBroadcastBox{padding:9px;border-top:1px solid rgba(220,235,245,.2);background:rgba(255,255,255,.045);display:flex;flex-direction:column;gap:7px}#wcBroadcastBox input{width:100%;box-sizing:border-box;border:1px solid rgba(220,235,245,.3);border-radius:8px;padding:9px;background:rgba(8,15,22,.55);color:#f2f6fa}#wcBroadcastBox>div{display:flex;gap:6px}#wcBroadcastBox button,#wcClearHistory{border:1px solid rgba(220,235,245,.28);border-radius:7px;padding:7px 9px;background:rgba(255,255,255,.09);color:inherit;cursor:pointer}#wcBroadcastSend{flex:1;background:rgba(31,143,138,.45)!important}\n#agentChatHead{display:flex;align-items:center;justify-content:space-between;gap:8px}#agentClearChat{flex:0 0 auto;border:1px solid var(--line);border-radius:7px;padding:6px 9px;background:var(--card);color:var(--fg);cursor:pointer;font:inherit;font-size:12px}\n#side.command-center{background:rgba(18,35,28,.82);border-color:rgba(176,215,190,.25);padding:16px}#side.command-center h3{font-size:17px;letter-spacing:.04em}#side.command-center .cc-muted{color:#c1d5c8;font-size:12px}#side.command-center .cc-statgrid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin:12px 0}#side.command-center .cc-stat{background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.12);border-radius:11px;padding:11px}#side.command-center .cc-stat strong{display:block;font-size:25px;color:#fff}#side.command-center .cc-section{margin-top:15px;padding-top:12px;border-top:1px solid rgba(255,255,255,.16)}#side.command-center .cc-agent{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:8px 9px;border-radius:9px;background:rgba(255,255,255,.055);margin:5px 0;cursor:pointer}#side.command-center .cc-agent:hover{background:rgba(255,255,255,.13)}#side.command-center .cc-dot{display:inline-block;width:8px;height:8px;border-radius:50%;background:#8bcf9b;margin-right:7px}#side.command-center .cc-activity{font-size:12px;color:#e1ebe4;padding:7px 0;border-bottom:1px solid rgba(255,255,255,.08);overflow-wrap:anywhere}#side.command-center .cc-action{width:100%;padding:9px 10px;margin-top:7px;border:1px solid rgba(255,255,255,.2);border-radius:9px;background:rgba(255,255,255,.09);color:#f2f6fa;text-align:left;cursor:pointer}\n\n/* Symmetric, aligned side panels */\n#worldchat{left:12px!important;right:auto!important;top:12px!important;bottom:12px!important;width:min(320px,calc((100vw - 48px)/2))!important;max-width:none!important;height:auto!important;max-height:none!important}\n#side{left:auto!important;right:12px!important;top:12px!important;bottom:12px!important;width:min(320px,calc((100vw - 48px)/2))!important;max-width:none!important;height:auto!important;max-height:none!important;transform:translateX(115%)}#side.open{transform:none!important}\n@media(max-width:700px){#worldchat{left:8px!important;top:8px!important;bottom:8px!important;width:min(44vw,280px)!important;max-width:none!important;height:auto!important;max-height:none!important}#side{right:8px!important;top:8px!important;bottom:8px!important;width:min(44vw,280px)!important;max-width:none!important;height:auto!important;max-height:none!important;transform:translateX(115%)}#side.open{transform:none!important}}\n.agent-profile{display:flex;flex-direction:column;gap:10px;padding:24px 4px 14px;min-width:0}.agent-profile>h3{font-size:20px;margin:0}.agent-profile-row{display:flex;align-items:center;gap:13px;min-width:0}.agent-profile canvas{width:88px;height:88px;flex:none;border-radius:50%;background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.22)}.agent-profile-copy{min-width:0}.agent-profile-copy p{font-size:12px;line-height:1.45;color:#dce8e1;margin:0;overflow-wrap:anywhere}.agent-mode{display:flex;gap:6px;padding:5px;border-radius:10px;background:rgba(0,0,0,.2);margin:4px 0 10px}.agent-mode button{flex:1;padding:9px;border:1px solid transparent;border-radius:8px;background:transparent;color:#e8f0eb;font-weight:700;cursor:pointer}.agent-mode button.active{background:rgba(31,143,138,.65);border-color:rgba(255,255,255,.22)}#agentChat{min-height:0;height:calc(100% - 150px);margin-top:0;border-top:0;padding-top:0}#agentTranscript{max-height:none;min-height:80px}#agentFiles{border-top:1px solid rgba(255,255,255,.18);padding-top:9px;margin-top:8px;overflow:auto;max-height:38%}#agentFiles[hidden]{display:none}.agent-files-head{display:flex;justify-content:space-between;gap:8px;font-size:12px;margin-bottom:8px}.agent-upload,.agent-clear-files{display:block;width:100%;padding:9px;border:1px dashed rgba(255,255,255,.3);border-radius:8px;text-align:center;background:rgba(255,255,255,.08);color:#f2f6fa;cursor:pointer;font-size:12px;margin:6px 0}.agent-clear-files{border-style:solid;background:rgba(170,70,70,.2)}.agent-file-row{display:flex;align-items:center;justify-content:space-between;gap:6px;padding:7px 0;border-bottom:1px solid rgba(255,255,255,.1);font-size:11px}.agent-file-row>span{min-width:0;overflow-wrap:anywhere}.agent-file-row>div{display:flex;gap:4px;flex:none}.agent-file-row button{padding:5px 7px;border:1px solid rgba(255,255,255,.2);border-radius:6px;background:rgba(255,255,255,.08);color:#fff;font-size:11px}.agent-task-section{border:1px solid rgba(220,235,245,.18);border-radius:9px;padding:8px;margin-bottom:10px;background:rgba(255,255,255,.045)}.agent-task-head{display:flex;align-items:center;justify-content:space-between;gap:8px}.agent-task-head strong{font-size:12px}.agent-task-head button{padding:5px 8px;border:1px solid rgba(255,255,255,.2);border-radius:7px;background:rgba(255,255,255,.08);color:#fff;font-size:11px}.agent-task-card{padding:8px 0;border-bottom:1px solid rgba(255,255,255,.12);font-size:11px}.agent-task-card:last-child{border-bottom:0}.agent-task-card p{white-space:pre-wrap;overflow-wrap:anywhere;margin:6px 0;color:#e8f0eb}.agent-task-meta{display:block;opacity:.7;margin-top:4px}.agent-task-status{font-size:10px;padding:3px 6px;border:1px solid rgba(255,255,255,.22);border-radius:999px;white-space:nowrap}.agent-task-card details{margin-top:6px}.agent-task-card summary{cursor:pointer;color:#b8e2d2}.agent-task-result{white-space:pre-wrap;overflow-wrap:anywhere;max-height:220px;overflow:auto;background:rgba(0,0,0,.18);padding:7px;border-radius:7px;margin-top:6px}.agent-task-error{color:#ffb7a9!important}\n\n#side{display:flex!important;flex-direction:column!important;overflow:hidden!important;box-sizing:border-box!important}\n#side #agentChat{display:flex!important;flex:1 1 auto!important;flex-direction:column!important;height:auto!important;min-height:0!important;overflow:hidden!important}\n#side #agentTranscript{flex:1 1 auto!important;min-height:72px!important;max-height:none!important;overflow:auto!important}\n#side #agentComposer{display:flex!important;flex:0 0 auto!important;position:sticky!important;bottom:0!important;padding:8px 0 max(8px,env(safe-area-inset-bottom))!important;background:rgba(16,34,27,.98)!important;z-index:5!important}\n#side #agentComposer input{min-width:0!important;width:0!important;flex:1 1 auto!important}\n#side #agentComposer button{display:block!important;flex:0 0 auto!important;min-width:64px!important}\n.agent-profile{padding:24px 0 12px!important}\n.agent-banner{min-height:132px;padding:12px;border-radius:13px;background-color:#244536;background-size:cover;background-position:center;display:flex;align-items:flex-end;border:1px solid rgba(255,255,255,.14)}\n.agent-profile-row{display:flex;align-items:center;gap:10px;min-width:0;width:100%}\n.agent-profile img{width:58px;height:58px;flex:none;border-radius:50%;object-fit:cover;background:#315c4a;border:2px solid rgba(255,255,255,.85);box-shadow:0 2px 12px rgba(0,0,0,.35)}\n.agent-profile-copy{min-width:0;flex:1;text-shadow:0 1px 4px #000}\n.agent-profile-copy h3{font-size:17px;margin:0 0 5px;color:#fff}\n.agent-profile-copy p{font-size:11px;line-height:1.35;color:#f0f5f1;margin:0;max-height:76px;overflow:auto}\n/* Reliable full-screen settings scrolling and a prominent settings control */\n#settings{position:fixed!important;inset:0!important;width:100vw!important;height:100dvh!important;max-height:100dvh!important;overflow-x:hidden!important;overflow-y:auto!important;overscroll-behavior-y:contain!important;-webkit-overflow-scrolling:touch!important;touch-action:pan-y!important;z-index:100!important;padding:12px 14px calc(48px + env(safe-area-inset-bottom))!important}\n#settings .settings-panel{min-height:0!important;height:auto!important;padding-bottom:48px!important}\n#gear{top:12px!important;right:12px!important;z-index:1000!important;min-width:132px!important;height:46px!important;display:block!important;pointer-events:auto!important}\n\n\nbody.editing #worldchat,body.editing #wcPill,body.editing #side,body.editing #hint{display:none!important}\n#tools{max-height:40vh;overflow:auto}\n\n.api-top{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin:6px 0 14px}.api-top button{padding:9px 14px;border:1px solid var(--acc);border-radius:9px;background:var(--acc);color:#fff;font-weight:700;cursor:pointer}\n.api-badge{display:inline-block;font-size:11px;font-weight:700;padding:2px 7px;border-radius:999px;border:1px solid var(--line);opacity:.85}.api-badge.ok{color:#1d7a4c;border-color:#7cc8a0;background:#e7f6ee}.api-badge.bad{color:#a2372a;border-color:#e5a59b;background:#fbecea}\n.api-route{border:2px solid var(--acc)!important}.api-route-checks{display:flex;gap:6px;flex-wrap:wrap;margin:8px 0}\n.api-matrix-wrap{overflow-x:auto}.api-matrix{border-collapse:collapse;width:100%;min-width:640px;font-size:13px}.api-matrix th,.api-matrix td{border:1px solid var(--line);padding:7px 8px;text-align:left;vertical-align:top}.api-matrix th{background:var(--bg);font-size:12px}.api-matrix select{display:block;width:100%;margin:2px 0;padding:5px;border:1px solid var(--line);border-radius:7px;background:var(--card);color:var(--fg);font-size:12px}.api-matrix select[data-fb]{opacity:.8;font-size:11px}\n#viewControls{left:50%!important;right:auto!important;bottom:12px!important;top:auto!important;transform:translateX(-50%)!important;z-index:7!important}body.editing #viewControls{bottom:auto!important;top:12px!important}\n\n.sheet-preview{display:flex;flex-direction:column;gap:10px;margin-top:12px}.sheet-row{display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding:8px;border:1px solid var(--line);border-radius:10px;background:repeating-conic-gradient(#eef1f4 0 25%,#fff 0 50%) 0 0/16px 16px}.sheet-row b{min-width:170px;font-size:12px}.sheet-row canvas{position:static!important;inset:auto!important;max-width:100%;image-rendering:auto;cursor:default!important}\n#c,#c:active{cursor:default}body.editing #c{cursor:crosshair}\n@media(min-width:701px){#side.command-center{top:70px!important}}.sheet-live{border-left:2px solid var(--acc);padding-left:8px}\n/* ===== Unified dark-glass panels ===== */\n#worldchat{background:rgba(20,26,34,.86)!important;border-color:rgba(255,255,255,.12)!important;backdrop-filter:blur(12px)!important;-webkit-backdrop-filter:blur(12px)!important;box-shadow:0 10px 30px rgba(0,0,0,.28)!important}\n#wcHead{background:linear-gradient(180deg,rgba(255,255,255,.06),transparent)!important;border-bottom-color:rgba(255,255,255,.1)!important}#wcHead h3{letter-spacing:.06em;font-size:14px}\n#wcControls select{background:rgba(0,0,0,.28)!important;color:#f2f6fa!important;border-color:rgba(255,255,255,.16)!important}\n.wc-thread{background:rgba(255,255,255,.05)!important;border-color:rgba(255,255,255,.1)!important;transition:background .15s,border-color .15s}.wc-thread:hover{background:rgba(255,255,255,.09)!important}.wc-thread small{letter-spacing:.04em}\n#wcBroadcastBox{background:rgba(0,0,0,.18)!important;border-top-color:rgba(255,255,255,.1)!important}#wcBroadcastBox input{background:rgba(0,0,0,.3)!important;border-color:rgba(255,255,255,.18)!important}#wcBroadcastSend{background:#1f8f8a!important;border-color:transparent!important;font-weight:700}\n#side.agent-panel,#side.command-center{background:rgba(20,26,34,.88)!important;border-color:rgba(255,255,255,.12)!important;box-shadow:0 10px 30px rgba(0,0,0,.3)!important}\n#side.command-center .cc-stat{background:rgba(255,255,255,.06)!important;border-color:rgba(255,255,255,.1)!important}\n#hint{background:rgba(20,26,34,.78)!important;color:#e9eef3!important;border:1px solid rgba(255,255,255,.14)!important;backdrop-filter:blur(8px)}\n#gear{background:rgba(20,26,34,.88)!important;color:#fff!important;border:1px solid rgba(255,255,255,.18)!important;border-radius:12px!important;box-shadow:0 6px 18px rgba(0,0,0,.25)!important;letter-spacing:.04em}\n#viewControls{background:rgba(20,26,34,.85)!important;border-color:rgba(255,255,255,.14)!important}#viewControls button{background:rgba(255,255,255,.08)!important;color:#fff!important;border:1px solid rgba(255,255,255,.12)!important;border-radius:9px!important}\n#wcPill{background:rgba(20,26,34,.88)!important}\n/* ===== World Chat collapse ===== */\n#wcCollapse{border:1px solid rgba(220,235,245,.28);border-radius:7px;padding:7px 10px;background:rgba(255,255,255,.09);color:inherit;cursor:pointer;font-weight:700}\n#worldchat.collapsed{display:none!important}\n#wcPill{position:absolute;z-index:6;left:12px;top:12px;display:flex;align-items:center;gap:7px;padding:9px 13px;border:1px solid rgba(220,235,245,.3);border-radius:999px;background:rgba(14,24,21,.82);backdrop-filter:blur(8px);-webkit-backdrop-filter:blur(8px);color:#f2f6fa;font:inherit;font-size:13px;font-weight:700;cursor:pointer;box-shadow:0 4px 16px #0003}\n#wcPill[hidden]{display:none}\n#wcUnread{min-width:18px;padding:1px 6px;border-radius:999px;background:#e0614f;color:#fff;font-size:11px;text-align:center}\n#wcUnread:empty{display:none}\n/* ===== Media attachments in chat ===== */\n#side.agent-panel .att-list{display:flex;flex-direction:column;gap:6px;margin-top:6px;max-width:86%}\n#side.agent-panel .msg.me .att-list{align-items:flex-end}\n#side.agent-panel .att-img{display:block;max-width:100%;max-height:240px;border-radius:12px;border:1px solid rgba(255,255,255,.18);cursor:zoom-in;background:rgba(0,0,0,.25);object-fit:contain}\n#side.agent-panel .att-video{display:block;width:100%;max-width:360px;max-height:260px;border-radius:12px;background:#000}\n#side.agent-panel .att-audio{width:min(300px,100%);height:40px}\n#side.agent-panel .att-file{display:flex;align-items:center;gap:8px;padding:8px 11px;border:1px solid rgba(255,255,255,.18);border-radius:11px;background:rgba(255,255,255,.07);color:#fff;text-decoration:none;font-size:12.5px;overflow-wrap:anywhere}\n#side.agent-panel .att-file:hover{background:rgba(255,255,255,.14)}\n#side.agent-panel .att-cap{font-size:11px;opacity:.65;margin:0 4px}\n#apLightbox{position:fixed;inset:0;z-index:2000;background:rgba(0,0,0,.88);display:flex;align-items:center;justify-content:center;padding:20px;cursor:zoom-out}\n#apLightbox[hidden]{display:none}\n#apLightbox img{max-width:100%;max-height:100%;border-radius:8px}\n#apLightbox a{position:absolute;right:16px;bottom:16px;padding:9px 14px;border-radius:9px;background:#1f8f8a;color:#fff;text-decoration:none;font-weight:700}\n\n#side.agent-panel .ap-newtask{width:100%;padding:11px;margin-bottom:12px;border:1px solid #5fd0c4;border-radius:11px;background:rgba(31,143,138,.28);color:#fff;font:inherit;font-weight:700;font-size:13px;cursor:pointer}\n#side.agent-panel .ap-newtask[hidden],#side.agent-panel .ap-taskform[hidden]{display:none}\n#side.agent-panel .ap-taskform{display:flex;flex-direction:column;gap:10px;padding:12px;margin-bottom:14px;border:1px solid rgba(95,208,196,.45);border-radius:12px;background:rgba(31,143,138,.12)}\n#side.agent-panel .ap-taskform>label{display:flex;flex-direction:column;gap:5px;font-size:12px;font-weight:700}\n#side.agent-panel .ap-taskform input:not([type=checkbox]):not([type=file]),#side.agent-panel .ap-taskform textarea{padding:9px 10px;border:1px solid rgba(255,255,255,.22);border-radius:9px;background:rgba(0,0,0,.3);color:#fff;font:inherit;font-size:13.5px;font-weight:400;resize:vertical}\n#side.agent-panel .ap-reffiles{display:flex;flex-direction:column;gap:6px;font-size:12px}\n#side.agent-panel .ap-reffiles small{opacity:.6;font-size:11px;line-height:1.35}\n#side.agent-panel .ap-reffiles-head{display:flex;justify-content:space-between;align-items:center}\n#side.agent-panel .ap-upload-inline{cursor:pointer}\n#side.agent-panel #apRefList{display:flex;flex-direction:column;gap:4px;max-height:150px;overflow:auto;opacity:.95}\n#side.agent-panel .ap-refitem{display:flex;align-items:center;gap:8px;padding:6px 8px;border-radius:8px;background:rgba(255,255,255,.05);cursor:pointer;overflow-wrap:anywhere}\n#side.agent-panel .ap-refitem input{accent-color:#1f8f8a;flex:none}\n#side.agent-panel .ap-formrow{display:flex;justify-content:flex-end;gap:8px}\n#side.agent-panel .ap-primary{padding:8px 14px;border:0;border-radius:9px;background:#1f8f8a;color:#fff;font:inherit;font-weight:700;cursor:pointer}\n#side.agent-panel .ap-primary:disabled{opacity:.55}\n#side.agent-panel .ap-formstatus{font-size:12px;opacity:.8}#side.agent-panel .ap-formstatus:empty{display:none}\n/* ===== Chat panel v2 (agent panel) ===== */\n.wc-thread.active{border-color:#5fd0c4!important;background:rgba(31,143,138,.32)!important;color:#fff!important}\n#side.agent-panel{padding:0!important;top:70px!important;width:min(440px,calc(100vw - 360px))!important;min-width:340px;background:rgba(14,24,21,.86)!important;backdrop-filter:blur(12px);-webkit-backdrop-filter:blur(12px);border-color:rgba(220,235,245,.18)!important;gap:0}\n#side.agent-panel .ap-head{position:relative;flex:0 0 auto;padding:12px 12px 0;background-color:#1d3a2e;background-size:cover;background-position:center;border-bottom:1px solid rgba(255,255,255,.1)}\n#side.agent-panel .ap-row{display:flex;align-items:center;gap:10px;min-width:0}\n#side.agent-panel .ap-avatar{width:44px;height:44px;flex:none;border-radius:50%;object-fit:cover;background:#315c4a;border:2px solid rgba(255,255,255,.85)}\n#side.agent-panel .ap-id{flex:1;min-width:0;text-shadow:0 1px 3px #000}\n#side.agent-panel .ap-id h3{margin:0;font-size:16px;line-height:1.2;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n#side.agent-panel .ap-sub{display:flex;align-items:center;gap:6px;font-size:11.5px;opacity:.85;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}\n#side.agent-panel .ap-dot{width:7px;height:7px;border-radius:50%;background:#5fd08a;flex:none}\n#side.agent-panel .ap-icon{flex:none;width:32px;height:32px;display:grid;place-items:center;border:1px solid rgba(255,255,255,.2);border-radius:9px;background:rgba(0,0,0,.28);color:#fff;cursor:pointer;font-size:15px;padding:0}\n#side.agent-panel .ap-icon:hover{background:rgba(255,255,255,.16)}\n#side.agent-panel #x{float:none;width:32px;height:32px;border-radius:9px;background:rgba(0,0,0,.28);color:#fff;border:1px solid rgba(255,255,255,.2)}\n#side.agent-panel .ap-about{margin:8px 0 0;font-size:12px;line-height:1.45;color:#e6efe9;text-shadow:0 1px 3px #000}\n#side.agent-panel .ap-about summary{cursor:pointer;opacity:.8;font-size:11.5px;list-style:none}\n#side.agent-panel .ap-about summary::-webkit-details-marker{display:none}\n#side.agent-panel .ap-about summary::after{content:' ▾'}#side.agent-panel .ap-about[open] summary::after{content:' ▴'}\n#side.agent-panel .ap-about p{margin:6px 0 0;max-height:110px;overflow:auto}\n#side.agent-panel .ap-tabs{display:flex;gap:2px;margin-top:10px}\n#side.agent-panel .ap-tabs button{flex:1;padding:9px 6px 10px;border:0;border-bottom:2px solid transparent;background:transparent;color:rgba(255,255,255,.72);font:inherit;font-size:13px;font-weight:700;cursor:pointer}\n#side.agent-panel .ap-tabs button.active{color:#fff;border-bottom-color:#5fd0c4}\n#side.agent-panel .ap-tabs .ap-count{display:inline-block;min-width:16px;margin-left:5px;padding:1px 5px;border-radius:999px;background:rgba(255,255,255,.16);font-size:10.5px;font-weight:700}\n#side.agent-panel .ap-tabs .ap-count:empty{display:none}\n#side.agent-panel .ap-pane{flex:1 1 auto;min-height:0;display:flex;flex-direction:column}\n#side.agent-panel .ap-pane[hidden]{display:none!important}#side.agent-panel #agentChat[hidden]{display:none!important}#side.agent-panel #agentTranscript{display:flex!important;flex-direction:column}@media(pointer:coarse){#side.agent-panel .ap-hintline{display:none}}\n#side.agent-panel #agentTranscript{flex:1 1 auto!important;min-height:0!important;overflow-y:auto!important;padding:14px 14px 6px;font-size:13.5px;scroll-behavior:smooth}\n#side.agent-panel .msg{display:flex;flex-direction:column;align-items:flex-start;margin:0 0 10px;max-width:100%}\n#side.agent-panel .msg.me{align-items:flex-end}\n#side.agent-panel .msg .who{font-size:11px;font-weight:700;opacity:.75;margin:0 0 3px 4px}\n#side.agent-panel .msg .bubble{max-width:86%;padding:9px 12px;border-radius:14px 14px 14px 4px;background:rgba(255,255,255,.11);line-height:1.45;white-space:pre-wrap;overflow-wrap:anywhere}\n#side.agent-panel .msg.me .bubble{background:#1f8f8a;color:#fff;border-radius:14px 14px 4px 14px}\n#side.agent-panel .msg .at{font-size:10.5px;opacity:.55;margin:3px 6px 0}\n#side.agent-panel .msg.cont{margin-top:-6px}\n#side.agent-panel .msg.sys{align-items:center}\n#side.agent-panel .msg.sys .bubble{max-width:92%;background:rgba(255,200,120,.12);border:1px solid rgba(255,200,120,.25);color:#ffe3bd;font-size:12px;border-radius:9px;text-align:center}\n#side.agent-panel .typing .bubble{display:flex;gap:4px;padding:12px 14px}\n#side.agent-panel .typing i{width:6px;height:6px;border-radius:50%;background:#fff;opacity:.4;animation:apdot 1s infinite}\n#side.agent-panel .typing i:nth-child(2){animation-delay:.15s}#side.agent-panel .typing i:nth-child(3){animation-delay:.3s}\n@keyframes apdot{0%,60%,100%{opacity:.25;transform:none}30%{opacity:.9;transform:translateY(-3px)}}\n#side.agent-panel .ap-empty{margin:auto;text-align:center;padding:24px 10px;opacity:.9}\n#side.agent-panel .ap-empty b{display:block;font-size:14px;margin-bottom:4px}\n#side.agent-panel .ap-empty small{opacity:.7;font-size:12px}\n#side.agent-panel .ap-chips{display:flex;flex-wrap:wrap;justify-content:center;gap:6px;margin-top:12px}\n#side.agent-panel .ap-chips button{padding:7px 11px;border:1px solid rgba(255,255,255,.22);border-radius:999px;background:rgba(255,255,255,.07);color:#fff;font:inherit;font-size:12px;cursor:pointer}\n#side.agent-panel .ap-chips button:hover{background:rgba(31,143,138,.4)}\n#side.agent-panel .ap-jump{position:absolute;left:50%;transform:translateX(-50%);bottom:84px;padding:6px 12px;border-radius:999px;border:1px solid rgba(255,255,255,.25);background:rgba(10,20,17,.92);color:#fff;font-size:12px;cursor:pointer;z-index:6}\n#side.agent-panel .ap-jump[hidden]{display:none}\n#side.agent-panel #agentComposer{position:static!important;display:flex!important;align-items:flex-end;gap:8px;margin:0!important;padding:10px 12px max(10px,env(safe-area-inset-bottom))!important;border-top:1px solid rgba(255,255,255,.1);background:rgba(10,20,17,.6)!important}\n#side.agent-panel #agentMessage{flex:1 1 auto!important;width:auto!important;min-width:0!important;resize:none;max-height:140px;min-height:42px;padding:11px 12px;border:1px solid rgba(255,255,255,.22);border-radius:12px;background:rgba(0,0,0,.3);color:#fff;font:inherit;font-size:14px;line-height:1.35;box-sizing:border-box}\n#side.agent-panel #agentMessage:focus{outline:none;border-color:#5fd0c4}\n#side.agent-panel #agentMessage:disabled{opacity:.6}\n#side.agent-panel #agentSend{flex:none!important;min-width:0!important;width:42px;height:42px;padding:0;border:0;border-radius:12px;background:#1f8f8a;color:#fff;font-size:18px;cursor:pointer;display:grid!important;place-items:center}\n#side.agent-panel #agentSend:disabled{opacity:.4;cursor:default}\n#side.agent-panel .ap-hintline{padding:0 14px 8px;font-size:10.5px;opacity:.5;background:rgba(10,20,17,.6)}\n#side.agent-panel .ap-scroll{flex:1 1 auto;min-height:0;overflow-y:auto;padding:12px 14px}\n#side.agent-panel .ap-bar{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:10px;font-size:12px}\n#side.agent-panel .ap-bar span{opacity:.7}\n#side.agent-panel .ap-btn{padding:6px 10px;border:1px solid rgba(255,255,255,.22);border-radius:8px;background:rgba(255,255,255,.08);color:#fff;font:inherit;font-size:12px;cursor:pointer}\n#side.agent-panel .ap-btn.danger{border-color:rgba(255,130,120,.35);background:rgba(170,70,70,.18);color:#ffcfc9}\n#side.agent-panel .agent-task-card{padding:11px 12px;margin-bottom:8px;border:1px solid rgba(255,255,255,.13);border-radius:11px;background:rgba(255,255,255,.05);font-size:12.5px}\n#side.agent-panel .agent-task-card:last-child{border-bottom:1px solid rgba(255,255,255,.13)}\n#side.agent-panel .agent-task-head strong{font-size:13px}\n#side.agent-panel #agentTaskList:not(:has(.agent-task-card)),#side.agent-panel #agentFileList:not(:has(.agent-file-row)){opacity:.7;font-size:12.5px;padding:14px 4px;text-align:center}\n#side.agent-panel .agent-upload{display:flex;flex-direction:column;align-items:center;gap:3px;padding:18px 10px;margin:0 0 12px;border:1.5px dashed rgba(255,255,255,.3);border-radius:12px;font-size:13px}\n#side.agent-panel .agent-upload small{opacity:.65;font-size:11px;margin:0}\n#side.agent-panel .agent-upload.drag{border-color:#5fd0c4;background:rgba(31,143,138,.22)}\n#side.agent-panel .agent-file-row{padding:9px 10px;margin-bottom:6px;border:1px solid rgba(255,255,255,.12);border-radius:10px;background:rgba(255,255,255,.04);font-size:12px}\n#side.agent-panel .agent-file-row button{padding:6px 9px;font-size:11.5px}\n#side.agent-panel .agent-clear-files{width:auto;display:inline-block;margin:8px 0 0;padding:7px 11px;font-size:12px}\n#side.agent-panel small{margin:0}\n@media(max-width:900px){#side.agent-panel{width:min(420px,calc(100vw - 24px))!important;min-width:0}}\n@media(max-width:700px){#side.agent-panel{left:8px!important;right:8px!important;top:62px!important;bottom:8px!important;width:auto!important;z-index:20!important;transform:translateY(110%)!important}#side.agent-panel.open{transform:none!important}#side.agent-panel #agentMessage{font-size:16px}}\n@media(orientation:landscape) and (max-height:600px){\n #worldchat{left:8px!important;top:8px!important;bottom:8px!important;width:min(300px,40vw)!important}\n #side.agent-panel{top:8px!important;bottom:8px!important;right:8px!important;left:auto!important;width:min(460px,calc(100vw - 16px))!important;min-width:0;transform:translateX(110%)!important}\n #side.agent-panel.open{transform:none!important}\n #office:has(#side.agent-panel.open) #gear{display:none!important}\n #side.agent-panel .ap-head{padding-top:8px}#side.agent-panel .ap-about{display:none}\n #side.agent-panel .ap-tabs{margin-top:4px}#side.agent-panel .ap-tabs button{padding:6px 6px 7px}\n #side.agent-panel .ap-hintline{display:none}#side.agent-panel #agentComposer{padding:7px 10px!important}\n #wcPill{left:8px;top:8px}\n #side.agent-panel .att-img,#side.agent-panel .att-video{max-height:150px}\n}\n\n.lc-row{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:8px 0}.lc-row label{display:flex;gap:6px;align-items:center;font-size:13px}\n.lc-level{font-size:11px;font-weight:700;padding:2px 7px;border-radius:999px;border:1px solid var(--line)}.lc-LOW{color:#8a6d1d;background:#fbf3dc}.lc-MEDIUM{color:#1d5f8a;background:#e3f0fa}.lc-HIGH{color:#1d7a4c;background:#e7f6ee}\n.lc-pre{white-space:pre-wrap;font:12px/1.5 system-ui,sans-serif;background:var(--bg);padding:8px;border-radius:8px}.lc-log{font-size:12px;padding:6px 0;border-bottom:1px solid var(--line)}.lc-item p{margin:6px 0;font-size:13px}\n.oa-play{padding:4px 9px;border:1px solid var(--line);border-radius:7px;background:var(--card);color:var(--fg);cursor:pointer}.bio-lines{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:8px}.bio-lines label{display:flex;flex-direction:column;gap:4px;font-size:12px}.bio-lines input{padding:8px;border:1px solid var(--line);border-radius:8px;background:var(--bg);color:var(--fg)}.bio-lines button{padding:4px 8px;border:1px solid var(--line);border-radius:7px;background:var(--card);color:var(--fg);align-self:flex-start}\n#ofReport{position:fixed;inset:0;z-index:3000;background:rgba(0,0,0,.55);display:flex;align-items:center;justify-content:center;padding:16px}#ofReport[hidden]{display:none}\n#ofModal{position:fixed;inset:0;z-index:3100;background:rgba(0,0,0,.55);display:flex;align-items:center;justify-content:center;padding:16px}#ofModal[hidden]{display:none}#ofModal h4{margin:12px 0 4px}.of-modal{background:var(--card);color:var(--fg);border:1px solid var(--line);border-radius:16px;max-width:640px;width:100%;max-height:86dvh;overflow:auto;padding:16px;box-shadow:0 12px 40px rgba(0,0,0,.4)}.of-modal-head{display:flex;justify-content:space-between;align-items:center;gap:10px}.of-modal-head h3{margin:0}.of-modal-head button{border:1px solid var(--line);background:var(--bg);color:var(--fg);border-radius:8px;padding:6px 10px}.of-report-text{white-space:pre-wrap;line-height:1.55;font-size:14px;margin:10px 0}\n.ap-voicebtn{flex:none!important;width:42px;height:42px;padding:0!important;border:1px solid rgba(255,255,255,.22)!important;border-radius:12px!important;background:rgba(0,0,0,.3)!important;color:#fff!important;font-size:18px;cursor:pointer;display:grid;place-items:center}.ap-voicebtn.on{background:#1f8f8a!important;color:#fff!important;border-color:#1f8f8a!important}.ap-voicebtn.rec{background:#c62828!important;color:#fff!important;animation:apPulse 1s infinite}@keyframes apPulse{50%{opacity:.6}}\n#ccPill{position:absolute;z-index:6;right:8px;top:64px;display:flex;align-items:center;gap:7px;padding:9px 13px;border:1px solid rgba(220,235,245,.3);border-radius:999px;background:rgba(20,26,34,.88);color:#f2f6fa;font:inherit;font-size:13px;font-weight:700;cursor:pointer;box-shadow:0 4px 16px #0003}#ccPill[hidden]{display:none}.cc-close{display:none;border:1px solid rgba(220,235,245,.3);background:transparent;color:inherit;border-radius:8px;padding:4px 9px;margin-left:6px}@media(max-width:700px) and (orientation:portrait){.cc-close{display:inline-block}#side.command-center{top:64px!important}#side.command-center .badge{display:none}#hint{display:none!important}}\n#office3d{position:absolute;inset:0;touch-action:none;cursor:grab}#office3d canvas{display:block;width:100%;height:100%}#view3d{font-weight:800;letter-spacing:.02em}#view3d.on{background:#1f8f8a!important;color:#fff!important}\n.rp-card{margin-top:10px}.rp-pick{display:flex;flex-direction:column;gap:6px;margin:8px 0}.rp-pick button{text-align:left;padding:8px 10px;border:1px solid var(--line);border-radius:9px;background:var(--card);color:var(--fg)}.rp-pick small{opacity:.7}.rp-details{margin:10px 0}.rp-details summary{cursor:pointer;font-size:13px}.rp-cols{display:grid;grid-template-columns:repeat(auto-fill,minmax(170px,1fr));gap:4px 10px;margin:8px 0}.rp-cols label{display:flex;gap:6px;align-items:center;font-size:12px}.rp-cols small{opacity:.6}.rp-ai{display:flex;gap:8px;align-items:center;margin:10px 0 6px;font-size:13px}.rp-focus{width:100%;padding:9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--fg);font:inherit}.rp-prev{width:100%;height:72vh;border:1px solid var(--line);border-radius:10px;margin-top:10px;background:#fff}#rpFVal{min-height:84px}\n.rp-row{display:flex;gap:8px;align-items:center;font-size:13px;margin:4px 0}\n</style></head><body>\n<div id=\"chips\"><label><input type=\"checkbox\" id=\"mesh\"> walk mesh</label><span class=\"m\" id=\"mode\">demo mode</span></div>\n<main><section id=\"office\"><canvas id=\"c\"></canvas><button id=\"gear\" aria-label=\"Open settings\">⚙ SETTINGS</button><button id=\"ccPill\" type=\"button\" hidden aria-label=\"Open Command Center\">📊 Office</button><div id=\"hint\">Drag to move · scroll, pinch or + / − to zoom · tap a character</div><div id=\"viewControls\" aria-label=\"Map view controls\"><button id=\"zoomOut\" title=\"Zoom out\" aria-label=\"Zoom out\">−</button><button id=\"viewReset\" title=\"Reset view\" aria-label=\"Reset view\">⌖</button><button id=\"zoomIn\" title=\"Zoom in\" aria-label=\"Zoom in\">+</button><button id=\"view3d\" title=\"Switch to 3D view\" aria-label=\"Switch to 3D view\">3D</button></div><aside id=\"side\"></aside><button id=\"wcPill\" type=\"button\" hidden aria-label=\"Open World Chat\">🌐 World chat<span id=\"wcUnread\"></span></button><aside id=\"worldchat\"><div id=\"wcHead\"><div style=\"display:flex;align-items:center;justify-content:space-between;gap:8px\"><h3>🌐 WORLD CHAT</h3><div style=\"display:flex;gap:6px\"><button id=\"wcClearHistory\" type=\"button\">Clear</button><button id=\"wcCollapse\" type=\"button\" title=\"Collapse World Chat\" aria-label=\"Collapse World Chat\">«</button></div></div><div id=\"wcControls\"><select id=\"wcFilter\"><option value=\"all\">All conversations</option><option value=\"direct\">Direct chats</option><option value=\"pair\">Agent to agent</option><option value=\"broadcast\">Broadcasts</option></select></div></div><div id=\"wcThreads\"></div><div id=\"wcBroadcastBox\"><input id=\"wcBroadcastText\" type=\"text\" maxlength=\"1000\" placeholder=\"Send a message to all agents…\"><div><button id=\"wcBroadcastSend\" type=\"button\">Send to all agents</button></div></div></aside>\n<aside id=\"tools\" hidden><div class=\"tl\"><button data-tool=\"pan\" class=\"on\">✋ Pan</button><button data-tool=\"move\">Move / resize</button><button data-tool=\"door\">+ Door</button><button data-tool=\"undoor\">− Door</button><button data-tool=\"addroom\">+ Room</button><button data-tool=\"delroom\">Delete</button><button data-tool=\"rename\">Rename</button><button data-tool=\"paint\">Paint path</button><button data-tool=\"erase\">Erase path</button><button data-tool=\"chair\">＋ Chair spot</button><button data-tool=\"table\">＋ Table spot</button><button data-tool=\"toilet\">＋ Toilet spot</button><button data-tool=\"waypoint\">＋ Movement point</button><button data-tool=\"clearpoints\">Clear points</button></div>\n<div class=\"tl\"><label style=\"font-size:12px\">Brush <select id=\"brush\"><option value=\"1\">S</option><option value=\"2\" selected>M</option><option value=\"3\">L</option></select></label><button id=\"tUndo\">Undo</button><button id=\"tSave\">Save</button><button id=\"tReset\" title=\"Replace the layout with the office-floor starter\">Reset to office</button><button id=\"tVillage\" title=\"Load the classic village layout\">Classic village</button><button id=\"tIO\">Export / Import</button></div>\n<div class=\"tl\"><input id=\"rname\" type=\"text\" value=\"New Room\" maxlength=\"28\" placeholder=\"Room name\" style=\"flex:1;min-width:120px\"></div><div id=\"tmsg\">Pick a tool. Use ✋ Pan to move the view; drag rooms or spots to move them, sides or corners to resize.</div><textarea id=\"tio\" rows=\"5\" hidden></textarea><div class=\"tl\" id=\"tioRow\" hidden><button id=\"tCopy\">Copy</button><button id=\"tApply\">Apply</button></div></aside></section>\n<section id=\"post\" hidden></section><section id=\"inbox\" hidden></section>\n<section id=\"settings\" hidden>\n  <div class=\"settings-panel\">\n    <div class=\"settings-topbar\"><h2>OFFIC8 SETTINGS</h2><button id=\"closeSettings\" type=\"button\">✕ Close Settings</button></div>\n    <div class=\"settings-tabs\" id=\"settingsTabs\">\n      <button data-st=\"edit\" class=\"on\">✏ Edit</button>\n      <button data-st=\"api\">🔑 API Management</button>\n      <button data-st=\"assets\">🗺 Map &amp; Sprites</button>\n      <button data-st=\"agents\">👤 Agents Bio</button><button data-st=\"skills\">🧠 Agents Skills</button><button data-st=\"learning\">🎓 Learning Center</button><button data-st=\"approvals\">📮 Approvals</button><button data-st=\"reports\">📊 Reports</button>\n    </div>\n    <div id=\"st-edit\" class=\"settings-pane\"><div class=\"settings-card\"><h2>Office Editor</h2><p>Move, resize and edit the office map. The existing editor tools remain available here.</p><div class=\"agent-actions\"><button id=\"openOfficeEditor\" class=\"primary\">Open Office Editor</button></div></div></div>\n    <div id=\"st-api\" class=\"settings-pane\" hidden><div class=\"settings-card\"><h2>🔑 API Management</h2><p>Choose the model route (Cloudflare AI Gateway or LiteLLM), register chat, image, speech and video models, check their health, and give each agent a main and a backup model per job. Provider keys never pass through this page: they live in your AI Gateway (or encrypted in LiteLLM).</p><div id=\"apiAuth\" class=\"api-auth\"></div><div id=\"apiRegistry\" hidden></div></div><div class=\"settings-card\" id=\"tgCard\"><h2>✈ Telegram</h2><p>Chat with your agents from Telegram (type to reach the Secretary, or start with /analyst, /developer and so on), receive their files, and get the Secretary's morning report. You link your own Telegram account with a one-time code, so no phone number is stored and only you receive messages.</p><div id=\"tgBody\"></div></div><div class=\"settings-card\" id=\"pcCard\"><h2>📇 Phone contacts</h2><p>People the Secretary may contact for you (for example your wife) by <b>Telegram voice message</b> (free) or phone call. The Secretary can only call people on this list, <b>every call waits for your OK</b> (here or with the Telegram button), and each call starts by saying it is an AI assistant calling on your behalf. It plays the message, listens once for a short reply, and reports the reply to you.</p><div id=\"pcBody\"></div></div></div>\n<div id=\"st-approvals\" class=\"settings-pane\" hidden><div class=\"settings-card\"><h2>📮 Approvals</h2><p>Everything an agent wants to make public waits here. The Inspector has already checked it and the Secretary has written the request. Only you can approve, and only approved items can be published.</p><div id=\"apvRoot\"></div></div></div>\n<div id=\"st-reports\" class=\"settings-pane\" hidden><div class=\"settings-card\"><h2>📊 Report maker</h2><p>Turn an Excel workbook (.xlsx) or CSV file into a PDF report: headline numbers, a summary, charts, breakdown tables and the data itself. Every number is calculated exactly on this device. If you tick <b>AI insights</b>, only the totals (never the rows) go to the Analyst. You can also ask any agent in chat: <i>\"make a report from Sales.xlsx\"</i>.</p><div id=\"rpRoot\"></div></div></div>\n<div id=\"st-learning\" class=\"settings-pane\" hidden><div class=\"settings-card\"><h2>🧭 Curriculum: LOW · MEDIUM · HIGH</h2><p>Structured lessons from GitHub (<code>learning/lessons</code>) for Social Media, Developer, Transcriptionist, Analyst, Inspector and Secretary.</p><div id=\"curRoot\"></div></div><div class=\"settings-card\"><h2>🎓 Agent Learning Center</h2><p>Every night from 12 to 5 AM (Philippine time) each agent studies its own field on the web. The Analyst and Inspector judge every lesson, approved lessons become part of the agent's instructions, and the Secretary reports in the morning.</p><div id=\"lcRoot\"></div></div></div>\n\n<div id=\"st-skills\" class=\"settings-pane\" hidden>\n<div class=\"settings-card\"><h2>📚 Skill library (from GitHub)</h2><p>Skills and lessons the agents actually use, with their sources and verified licenses.</p><div id=\"skLibRoot\"></div></div>\n<div class=\"settings-card\"><h2>🧠 Agents Skills</h2><p>Reviewed skill guides from DevelopersGlobal. These are operating instructions for OFFIC8 agents; adding them here does not automatically execute tools or enable agent-to-agent calls. Assign each skill to the agents that should follow it.</p><div class=\"skill-toolbar\"><button type=\"button\" id=\"saveSkillAssignments\" class=\"primary\">Save Skill Assignments</button><span id=\"skillSaveStatus\" role=\"status\">Assignments are stored in this browser.</span></div></div>\n<div class=\"settings-card skill-card\" data-skill=\"ai-output-validation\">\n<div class=\"agent-head\"><div><h3>🛡️ AI Output Validation</h3><small>category: test · version 1.0.0 · applies to any agent</small></div><a href=\"https://github.com/DevelopersGlobal/ai-agent-skills/blob/main/skills/ai-output-validation/SKILL.md\" target=\"_blank\" rel=\"noopener\">Open source ↗</a></div>\n<p>Validates, parses, and sanitizes AI-generated outputs before they reach end users or downstream systems. Use whenever an output feeds another agent, a database, a tool, or a programmatic workflow.</p>\n<h4>Required process</h4><ol><li><b>Define the output schema before prompting.</b> Use a minimal, versioned JSON Schema or typed model.</li><li><b>Prompt for structured output.</b> Explicitly request the schema format and use native structured-output features where available.</li><li><b>Validate and parse every response.</b> Never use raw model output directly. On parse failure, log the raw output and error, retry with clarification up to 2 times, then return a structured error.</li><li><b>Check semantic constraints.</b> Verify referenced IDs, valid dates, and consistency between fields such as action and confidence.</li><li><b>Sanitize for the destination.</b> Protect HTML against XSS, database writes against injection, and never execute generated code without sandboxing and review.</li><li><b>Monitor quality.</b> Track validation pass/fail rates, review samples, and alert when failures exceed 5%.</li></ol>\n<h4>Red flags</h4><p>Raw AI output used without schema validation; unguarded JSON parsing; generated SQL/code executed without review; missing validation logs; unsanitized HTML rendering.</p>\n<h4>Verification checklist</h4><ul><li>Output schema defined and versioned</li><li>Structured-output prompt used</li><li>Every response schema-validated</li><li>Up to 2 retries, then structured failure</li><li>Semantic checks and destination-appropriate sanitization</li><li>Validation metrics and failure alerts tracked</li></ul>\n<div class=\"skill-assign\"><b>Assign to agents</b><div class=\"skill-agent-options\" data-skill-agents=\"ai-output-validation\"></div></div>\n</div>\n<div class=\"settings-card skill-card\" data-skill=\"multi-agent-orchestration\">\n<div class=\"agent-head\"><div><h3>🕸️ Multi-Agent Orchestration</h3><small>category: plan · version 1.0.0 · applies to any agent</small></div><a href=\"https://github.com/DevelopersGlobal/ai-agent-skills/blob/main/skills/multi-agent-orchestration/SKILL.md\" target=\"_blank\" rel=\"noopener\">Open source ↗</a></div>\n<p>Designs and coordinates multi-agent pipelines where specialized agents collaborate. Defines communication protocols, failure handling, context/state management, and observability.</p>\n<h4>Required process</h4><ol><li><b>Design the agent network.</b> Define each agent's single responsibility, communication topology (pipeline, supervisor, or peer), structured data contracts, and who selects the next agent.</li><li><b>Manage context.</b> Give each agent only the context it needs; use shared state for cross-agent information, pass summaries instead of full transcripts, and include a task ID in every message.</li><li><b>Design for failure.</b> Set timeouts, retry with exponential backoff (maximum 3 retries), define fallbacks, cap call depth (for example, 10), checkpoint long workflows, and route exhausted failures to a dead-letter queue.</li><li><b>Use human checkpoints.</b> Require approval for irreversible actions, high-uncertainty or conflicting decisions, and sensitive operations.</li><li><b>Make the system observable.</b> Log inputs, outputs, duration, token usage, and errors; propagate trace IDs; track activity, success/failure, latency, token use, and alerts.</li></ol>\n<h4>Red flags</h4><p>Passing full conversation history between agents; missing timeouts; recursive calls without depth limits; no approval for irreversible actions; no distributed tracing; conflicting state updates without resolution.</p>\n<h4>Verification checklist</h4><ul><li>Clear agent roles, network, and data contracts</li><li>Minimal context at each boundary</li><li>Timeout, retry, and fallback for each call</li><li>Call-depth protection and checkpointing</li><li>Human approval for high-risk operations</li><li>Distributed tracing and failure-path tests</li></ul>\n<div class=\"skill-assign\"><b>Assign to agents</b><div class=\"skill-agent-options\" data-skill-agents=\"multi-agent-orchestration\"></div></div>\n</div>\n</div><div id=\"st-assets\" class=\"settings-pane\" hidden>\n<div class=\"settings-card\"><h2>🗺 Office Map Upload</h2><p>Upload a PNG, JPG, or WebP map image. It is saved in Cloudflare R2 and displayed as the office ground layer, behind the rooms, furniture, and agents. Recommended image ratio: 1200 × 810.</p><div class=\"settings-grid\"><label class=\"settings-field\"><span>Map image</span><input id=\"officeMapFile\" type=\"file\" accept=\"image/png,image/jpeg,image/webp\"></label></div><div class=\"agent-actions\"><button class=\"primary\" id=\"uploadOfficeMap\">Upload / Replace Map</button><button id=\"removeOfficeMap\">Remove Map</button></div><p id=\"officeMapMsg\" role=\"status\">Loading saved map…</p></div>\n<div class=\"settings-card\" id=\"sheetImport\"><h2>🎞 Import a 6-row sprite sheet</h2><p>Upload one sheet per character made with the 6-row prompt (rows: <b>Walking · Waving · Talking · Sitting/typing · Drinking coffee · Angry</b>) on a <b>solid green background</b>. OFFIC8 removes the green, finds every frame, lines them up on the same baseline and saves all animations at once (walk, run, wave, talk, idle, sit, work on PC, drink coffee, angry).</p>\n<div class=\"settings-grid\">\n<label class=\"settings-field\"><span>Character</span><select id=\"sheetAgent\"></select></label>\n<label class=\"settings-field\"><span>Sprite sheet (PNG / JPG / WebP)</span><input id=\"sheetFile\" type=\"file\" accept=\"image/png,image/jpeg,image/webp\"></label>\n<label class=\"settings-field\"><span>Frames per row</span><select id=\"sheetCols\"><option value=\"auto\">Detect automatically</option><option>2</option><option>3</option><option selected>4</option><option>5</option><option>6</option><option>8</option></select></label>\n<label class=\"settings-field\"><span>Green removal strength</span><input id=\"sheetTol\" type=\"range\" min=\"30\" max=\"160\" value=\"75\"></label>\n<label class=\"settings-field\"><span>Size on map</span><input id=\"sheetScale\" type=\"number\" min=\".5\" max=\"2.5\" step=\".05\" value=\"1.25\"></label><label class=\"settings-field\"><span>Character faces</span><select id=\"sheetFacing\"><option value=\"left\">Left (default)</option><option value=\"right\">Right</option></select></label>\n</div>\n<div class=\"agent-actions\"><button type=\"button\" id=\"sheetPrompt\">📋 Copy 6-row prompt for this character</button><button class=\"primary\" id=\"sheetSave\" disabled>Save all animations</button><span id=\"sheetMsg\" style=\"font-size:12px;opacity:.8;align-self:center\">Choose a character and a sheet to preview it.</span></div>\n<div id=\"sheetPreview\" class=\"sheet-preview\"></div></div>\n<div class=\"settings-card\"><h2>🧍 Character Animations</h2><p>Upload a separate horizontal sprite sheet for each character action. Each sheet is stored separately in the offic8 R2 bucket. One frame is shown at a time; frames are read from left to right.</p>\n<div class=\"settings-grid\">\n<label class=\"settings-field\"><span>Character</span><select id=\"spriteAgent\"></select></label>\n<label class=\"settings-field\"><span>Action / movement</span><select id=\"spriteAction\"></select></label>\n<label class=\"settings-field\"><span>Sprite sheet file</span><input id=\"spriteFile\" type=\"file\" accept=\"image/png,image/webp,image/gif,image/jpeg\"></label>\n<label class=\"settings-field\"><span>Frame width (px)</span><input id=\"spriteFrameW\" type=\"number\" min=\"1\" value=\"64\"></label>\n<label class=\"settings-field\"><span>Frame height (px)</span><input id=\"spriteFrameH\" type=\"number\" min=\"1\" value=\"64\"></label>\n<label class=\"settings-field\"><span>Frames in sheet</span><input id=\"spriteFrames\" type=\"number\" min=\"1\" max=\"100\" value=\"4\"></label>\n<label class=\"settings-field\"><span>Animation speed (FPS)</span><input id=\"spriteFps\" type=\"number\" min=\"1\" max=\"30\" value=\"8\"></label>\n<label class=\"settings-field\"><span>Character scale</span><input id=\"spriteScale\" type=\"number\" min=\".25\" max=\"4\" step=\".05\" value=\"1\"></label><label class=\"settings-field\"><span>Character faces</span><select id=\"spriteFacing\"><option value=\"left\">Left (default)</option><option value=\"right\">Right</option></select></label>\n</div>\n<div class=\"agent-actions\"><button class=\"primary\" id=\"uploadSprite\">Upload / Replace Action</button><button id=\"previewSprite\">Preview on Map</button><button id=\"clearSprite\">Remove This Action</button></div>\n<p id=\"spriteMsg\" role=\"status\">Choose a character and action to manage its animation.</p><div class=\"agent-actions\"><button type=\"button\" id=\"copySpritePrompt\">📋 Copy animation prompt</button></div>\n<div id=\"spriteActionList\" class=\"settings-grid\"></div>\n</div>\n<div class=\"settings-card\"><h3>Supported actions per character</h3><p>Idle · Sit · Walk · Run · Work on PC · Talk · Drink coffee · Wave (when you open an agent) · Angry (when a request fails). You can upload a different sheet for every action and every agent, or import one 6-row sheet above. Missing actions use a safe fallback animation.</p></div>\n</div>\n    <div id=\"st-agents\" class=\"settings-pane\" hidden>\n      <div class=\"settings-card\"><h2>👤 Agents Bio</h2><p>Configure each agent's identity, traits, Gemini voice, and voice presentation. Removing an agent here only removes the agent <b>from the map</b>; the bio/config remains saved.</p><div class=\"agent-actions\"><button id=\"addAllAgents\" class=\"primary\">＋ Add all to map</button><button id=\"removeAllAgents\">− Remove all from map</button></div></div>\n      <div class=\"settings-card\" id=\"rosterCard\"><h2>🧑‍💼 Team roster</h2><p>Every agent is stored in the OFFIC8 database. New agents can chat, receive tasks, hand work to each other and appear in World Chat straight away. Assign each one a model in API Management. Adding or changing agents requires the admin sign-in (API Management).</p><div id=\"rosterList\"></div><h3 style=\"margin:16px 0 8px\">＋ Add an agent</h3><form id=\"rosterForm\" class=\"settings-grid\"><label class=\"settings-field\"><span>Agent ID (permanent, e.g. marketing)</span><input name=\"id\" required pattern=\"[a-z][a-z0-9_-]{1,30}\" maxlength=\"31\" placeholder=\"marketing\"></label><label class=\"settings-field\"><span>Display name</span><input name=\"name\" required maxlength=\"60\" placeholder=\"Marketing Lead\"></label><label class=\"settings-field\"><span>Title</span><input name=\"title\" maxlength=\"120\" placeholder=\"Campaigns & Promotions\"></label><label class=\"settings-field\"><span>Colour</span><input name=\"color\" type=\"color\" value=\"#4f7f6f\"></label><label class=\"settings-field\" style=\"grid-column:1/-1\"><span>Responsibilities (what this agent handles — other agents use this to decide who to hand work to)</span><textarea name=\"role\" required maxlength=\"400\" placeholder=\"marketing campaigns, promotions, and customer outreach\"></textarea></label><div class=\"agent-actions\" style=\"grid-column:1/-1\"><button class=\"primary\" type=\"submit\">Add agent</button><span id=\"rosterStatus\" style=\"font-size:12px;opacity:.8;align-self:center\"></span></div></form></div>\n      <div class=\"settings-card\" id=\"officeAudioCard\"></div>\n      <div id=\"agentBioList\" class=\"settings-grid\"></div>\n    </div>\n  </div>\n</section></main>\n\n<script>\nwindow.addEventListener('error',e=>{try{let n=document.getElementById('boot-error');if(!n){n=document.createElement('pre');n.id='boot-error';n.style.cssText='position:fixed;z-index:99999;left:8px;right:8px;bottom:8px;max-height:45vh;overflow:auto;background:#3b1010;color:#fff;padding:12px;border:2px solid #ff7777;border-radius:10px;font:12px monospace;white-space:pre-wrap';document.body.appendChild(n)}n.textContent='OFFIC8 STARTUP ERROR\\\\n'+(e.message||'Unknown error')+'\\\\n'+(e.filename||'')+':'+(e.lineno||'')+':'+(e.colno||'');}catch(_){}});\nwindow.addEventListener('unhandledrejection',e=>{try{let n=document.getElementById('boot-error');if(!n){n=document.createElement('pre');n.id='boot-error';n.style.cssText='position:fixed;z-index:99999;left:8px;right:8px;bottom:8px;max-height:45vh;overflow:auto;background:#3b1010;color:#fff;padding:12px;border:2px solid #ff7777;border-radius:10px;font:12px monospace;white-space:pre-wrap';document.body.appendChild(n)}n.textContent='OFFIC8 ASYNC ERROR\\\\n'+String(e.reason||'Unknown rejection');}catch(_){}});\n\nconst O={\"w\":1200,\"h\":810,\"rooms\":[{\"id\":\"chief\",\"label\":\"Chief’s Office\",\"x\":70,\"y\":40,\"w\":265,\"h\":125,\"doors\":[[200,165]],\"open\":false},{\"id\":\"front\",\"label\":\"Front Office\",\"x\":410,\"y\":40,\"w\":320,\"h\":125,\"doors\":[[570,165]],\"open\":false},{\"id\":\"devlab\",\"label\":\"Development Lab\",\"x\":850,\"y\":40,\"w\":290,\"h\":125,\"doors\":[[995,165]],\"open\":false},{\"id\":\"cafe\",\"label\":\"Jhaim’s Café\",\"x\":122,\"y\":245,\"w\":190,\"h\":130,\"doors\":[[217,375]],\"open\":false},{\"id\":\"med\",\"label\":\"AI Medical Center\",\"x\":335,\"y\":245,\"w\":160,\"h\":130,\"doors\":[[415,375]],\"open\":false},{\"id\":\"research\",\"label\":\"Research Center\",\"x\":700,\"y\":245,\"w\":180,\"h\":130,\"doors\":[[790,375]],\"open\":false},{\"id\":\"qa\",\"label\":\"Quality & Verification\",\"x\":905,\"y\":245,\"w\":180,\"h\":130,\"doors\":[[995,375]],\"open\":false},{\"id\":\"arch\",\"label\":\"Architecture Studio\",\"x\":115,\"y\":440,\"w\":195,\"h\":160,\"doors\":[[212,440]],\"open\":false},{\"id\":\"zen\",\"label\":\"Zen Meeting Room\",\"x\":340,\"y\":440,\"w\":170,\"h\":160,\"doors\":[[425,440]],\"open\":false},{\"id\":\"media\",\"label\":\"Media Studio\",\"x\":700,\"y\":440,\"w\":175,\"h\":160,\"doors\":[[787,440]],\"open\":false},{\"id\":\"audio\",\"label\":\"Audio & Records\",\"x\":895,\"y\":440,\"w\":205,\"h\":160,\"doors\":[[997,440]],\"open\":false},{\"id\":\"post\",\"label\":\"Post Production\",\"x\":75,\"y\":662,\"w\":280,\"h\":113,\"doors\":[[215,662]],\"open\":false},{\"id\":\"garden\",\"label\":\"Garden & Gazebo\",\"x\":400,\"y\":655,\"w\":400,\"h\":130,\"doors\":[],\"open\":true},{\"id\":\"server\",\"label\":\"Server & Storage\",\"x\":860,\"y\":662,\"w\":280,\"h\":113,\"doors\":[[1000,662]],\"open\":false}],\"roads\":[{\"x\":62,\"y\":190,\"w\":1076,\"h\":32},{\"x\":62,\"y\":612,\"w\":1076,\"h\":32},{\"x\":62,\"y\":190,\"w\":32,\"h\":454},{\"x\":1106,\"y\":190,\"w\":32,\"h\":454},{\"x\":62,\"y\":395,\"w\":1076,\"h\":30},{\"x\":584,\"y\":190,\"w\":32,\"h\":454}],\"cross\":[{\"x\":64,\"y\":292,\"w\":28,\"h\":22},{\"x\":1108,\"y\":292,\"w\":28,\"h\":22},{\"x\":586,\"y\":288,\"w\":28,\"h\":22},{\"x\":586,\"y\":508,\"w\":28,\"h\":22},{\"x\":478,\"y\":397,\"w\":22,\"h\":26},{\"x\":722,\"y\":397,\"w\":22,\"h\":26}],\"nodes\":{\"secretary_desk\":{\"x\":500,\"y\":110},\"analyst_desk\":{\"x\":790,\"y\":310},\"inspector_desk\":{\"x\":995,\"y\":310},\"developer_desk\":{\"x\":995,\"y\":100},\"architect_desk\":{\"x\":212,\"y\":520},\"barista_desk\":{\"x\":217,\"y\":305},\"health_desk\":{\"x\":415,\"y\":305},\"social_desk\":{\"x\":787,\"y\":515},\"transcriptionist_desk\":{\"x\":997,\"y\":515},\"b1\":{\"x\":565,\"y\":392},\"b2\":{\"x\":635,\"y\":392},\"b3\":{\"x\":565,\"y\":432},\"b4\":{\"x\":635,\"y\":432},\"g1\":{\"x\":500,\"y\":720},\"g2\":{\"x\":520,\"y\":685},\"g3\":{\"x\":745,\"y\":675},\"g4\":{\"x\":660,\"y\":775},\"z1\":{\"x\":400,\"y\":520},\"z2\":{\"x\":455,\"y\":545},\"cs\":{\"x\":200,\"y\":125}},\"desks\":{\"secretary\":\"secretary_desk\",\"analyst\":\"analyst_desk\",\"inspector\":\"inspector_desk\",\"developer\":\"developer_desk\",\"architect\":\"architect_desk\",\"barista\":\"barista_desk\",\"health\":\"health_desk\",\"social\":\"social_desk\",\"transcriptionist\":\"transcriptionist_desk\"},\"spots\":{\"goof\":[\"b1\",\"b2\",\"b3\",\"b4\",\"g1\",\"g2\",\"g3\",\"g4\"],\"meet\":[\"z1\",\"z2\",\"cs\"],\"hall\":[]},\"furniture\":[{\"k\":\"table\",\"x\":140,\"y\":330,\"w\":36,\"h\":22},{\"k\":\"table\",\"x\":255,\"y\":330,\"w\":36,\"h\":22},{\"k\":\"counter\",\"x\":150,\"y\":262,\"w\":120,\"h\":18},{\"k\":\"bed\",\"x\":345,\"y\":262,\"w\":44,\"h\":20},{\"k\":\"bed\",\"x\":440,\"y\":262,\"w\":44,\"h\":20},{\"k\":\"table\",\"x\":150,\"y\":80,\"w\":80,\"h\":28},{\"k\":\"couch\",\"x\":600,\"y\":60,\"w\":110,\"h\":28},{\"k\":\"table\",\"x\":390,\"y\":500,\"w\":80,\"h\":30},{\"k\":\"couch\",\"x\":110,\"y\":705,\"w\":180,\"h\":26},{\"k\":\"bigdesk\",\"x\":880,\"y\":130,\"w\":80,\"h\":26},{\"k\":\"rack\",\"x\":880,\"y\":690,\"w\":26,\"h\":40},{\"k\":\"rack\",\"x\":915,\"y\":690,\"w\":26,\"h\":40},{\"k\":\"rack\",\"x\":950,\"y\":690,\"w\":26,\"h\":40},{\"k\":\"rack\",\"x\":985,\"y\":690,\"w\":26,\"h\":40},{\"k\":\"bench\",\"x\":555,\"y\":382,\"w\":26,\"h\":10},{\"k\":\"bench\",\"x\":620,\"y\":382,\"w\":26,\"h\":10},{\"k\":\"bench\",\"x\":555,\"y\":438,\"w\":26,\"h\":10},{\"k\":\"bench\",\"x\":620,\"y\":438,\"w\":26,\"h\":10}],\"blocks\":[],\"decor\":[{\"k\":\"tree\",\"x\":9,\"y\":-4},{\"k\":\"tree\",\"x\":10,\"y\":812},{\"k\":\"tree\",\"x\":28,\"y\":-5},{\"k\":\"tree\",\"x\":36,\"y\":803},{\"k\":\"tree\",\"x\":57,\"y\":3},{\"k\":\"tree\",\"x\":52,\"y\":810},{\"k\":\"tree\",\"x\":79,\"y\":-6},{\"k\":\"tree\",\"x\":77,\"y\":808},{\"k\":\"tree\",\"x\":106,\"y\":-5},{\"k\":\"tree\",\"x\":103,\"y\":803},{\"k\":\"tree\",\"x\":132,\"y\":0},{\"k\":\"tree\",\"x\":124,\"y\":811},{\"k\":\"tree\",\"x\":149,\"y\":-3},{\"k\":\"tree\",\"x\":158,\"y\":812},{\"k\":\"tree\",\"x\":181,\"y\":-6},{\"k\":\"tree\",\"x\":181,\"y\":811},{\"k\":\"tree\",\"x\":202,\"y\":-6},{\"k\":\"tree\",\"x\":199,\"y\":802},{\"k\":\"tree\",\"x\":228,\"y\":-4},{\"k\":\"tree\",\"x\":224,\"y\":808},{\"k\":\"tree\",\"x\":246,\"y\":2},{\"k\":\"tree\",\"x\":245,\"y\":811},{\"k\":\"tree\",\"x\":272,\"y\":2},{\"k\":\"tree\",\"x\":278,\"y\":804},{\"k\":\"tree\",\"x\":293,\"y\":3},{\"k\":\"tree\",\"x\":301,\"y\":812},{\"k\":\"tree\",\"x\":319,\"y\":-1},{\"k\":\"tree\",\"x\":317,\"y\":810},{\"k\":\"tree\",\"x\":351,\"y\":-5},{\"k\":\"tree\",\"x\":349,\"y\":802},{\"k\":\"tree\",\"x\":373,\"y\":-3},{\"k\":\"tree\",\"x\":371,\"y\":812},{\"k\":\"tree\",\"x\":396,\"y\":0},{\"k\":\"tree\",\"x\":400,\"y\":807},{\"k\":\"tree\",\"x\":419,\"y\":3},{\"k\":\"tree\",\"x\":419,\"y\":807},{\"k\":\"tree\",\"x\":440,\"y\":-3},{\"k\":\"tree\",\"x\":448,\"y\":804},{\"k\":\"tree\",\"x\":471,\"y\":6},{\"k\":\"tree\",\"x\":463,\"y\":803},{\"k\":\"tree\",\"x\":493,\"y\":-2},{\"k\":\"tree\",\"x\":492,\"y\":809},{\"k\":\"tree\",\"x\":513,\"y\":5},{\"k\":\"tree\",\"x\":515,\"y\":806},{\"k\":\"tree\",\"x\":541,\"y\":-5},{\"k\":\"tree\",\"x\":533,\"y\":810},{\"k\":\"tree\",\"x\":562,\"y\":-4},{\"k\":\"tree\",\"x\":568,\"y\":807},{\"k\":\"tree\",\"x\":582,\"y\":1},{\"k\":\"tree\",\"x\":586,\"y\":802},{\"k\":\"tree\",\"x\":614,\"y\":-5},{\"k\":\"tree\",\"x\":616,\"y\":810},{\"k\":\"tree\",\"x\":637,\"y\":6},{\"k\":\"tree\",\"x\":633,\"y\":807},{\"k\":\"tree\",\"x\":663,\"y\":-1},{\"k\":\"tree\",\"x\":661,\"y\":809},{\"k\":\"tree\",\"x\":685,\"y\":6},{\"k\":\"tree\",\"x\":683,\"y\":803},{\"k\":\"tree\",\"x\":701,\"y\":-2},{\"k\":\"tree\",\"x\":707,\"y\":813},{\"k\":\"tree\",\"x\":734,\"y\":-5},{\"k\":\"tree\",\"x\":724,\"y\":813},{\"k\":\"tree\",\"x\":759,\"y\":-2},{\"k\":\"tree\",\"x\":758,\"y\":811},{\"k\":\"tree\",\"x\":782,\"y\":1},{\"k\":\"tree\",\"x\":776,\"y\":813},{\"k\":\"tree\",\"x\":802,\"y\":4},{\"k\":\"tree\",\"x\":801,\"y\":802},{\"k\":\"tree\",\"x\":827,\"y\":-1},{\"k\":\"tree\",\"x\":822,\"y\":811},{\"k\":\"tree\",\"x\":845,\"y\":1},{\"k\":\"tree\",\"x\":844,\"y\":805},{\"k\":\"tree\",\"x\":880,\"y\":-2},{\"k\":\"tree\",\"x\":870,\"y\":813},{\"k\":\"tree\",\"x\":895,\"y\":0},{\"k\":\"tree\",\"x\":898,\"y\":809},{\"k\":\"tree\",\"x\":917,\"y\":-4},{\"k\":\"tree\",\"x\":923,\"y\":808},{\"k\":\"tree\",\"x\":948,\"y\":-2},{\"k\":\"tree\",\"x\":942,\"y\":808},{\"k\":\"tree\",\"x\":972,\"y\":-2},{\"k\":\"tree\",\"x\":975,\"y\":808},{\"k\":\"tree\",\"x\":993,\"y\":4},{\"k\":\"tree\",\"x\":994,\"y\":805},{\"k\":\"tree\",\"x\":1014,\"y\":-5},{\"k\":\"tree\",\"x\":1014,\"y\":804},{\"k\":\"tree\",\"x\":1039,\"y\":4},{\"k\":\"tree\",\"x\":1039,\"y\":802},{\"k\":\"tree\",\"x\":1067,\"y\":3},{\"k\":\"tree\",\"x\":1062,\"y\":806},{\"k\":\"tree\",\"x\":1088,\"y\":-6},{\"k\":\"tree\",\"x\":1086,\"y\":808},{\"k\":\"tree\",\"x\":1116,\"y\":-1},{\"k\":\"tree\",\"x\":1117,\"y\":811},{\"k\":\"tree\",\"x\":1137,\"y\":-4},{\"k\":\"tree\",\"x\":1143,\"y\":810},{\"k\":\"tree\",\"x\":1165,\"y\":4},{\"k\":\"tree\",\"x\":1166,\"y\":813},{\"k\":\"tree\",\"x\":1180,\"y\":1},{\"k\":\"tree\",\"x\":1192,\"y\":812},{\"k\":\"tree\",\"x\":37,\"y\":10},{\"k\":\"tree\",\"x\":1187,\"y\":10},{\"k\":\"tree\",\"x\":27,\"y\":29},{\"k\":\"tree\",\"x\":1192,\"y\":38},{\"k\":\"tree\",\"x\":27,\"y\":52},{\"k\":\"tree\",\"x\":1174,\"y\":53},{\"k\":\"tree\",\"x\":15,\"y\":83},{\"k\":\"tree\",\"x\":1172,\"y\":77},{\"k\":\"tree\",\"x\":23,\"y\":109},{\"k\":\"tree\",\"x\":1165,\"y\":101},{\"k\":\"tree\",\"x\":2,\"y\":133},{\"k\":\"tree\",\"x\":1171,\"y\":132},{\"k\":\"tree\",\"x\":8,\"y\":153},{\"k\":\"tree\",\"x\":1163,\"y\":149},{\"k\":\"tree\",\"x\":15,\"y\":181},{\"k\":\"tree\",\"x\":1186,\"y\":174},{\"k\":\"tree\",\"x\":18,\"y\":201},{\"k\":\"tree\",\"x\":1185,\"y\":203},{\"k\":\"tree\",\"x\":9,\"y\":221},{\"k\":\"tree\",\"x\":1193,\"y\":227},{\"k\":\"tree\",\"x\":32,\"y\":251},{\"k\":\"tree\",\"x\":1181,\"y\":245},{\"k\":\"tree\",\"x\":11,\"y\":269},{\"k\":\"tree\",\"x\":1183,\"y\":279},{\"k\":\"tree\",\"x\":18,\"y\":299},{\"k\":\"tree\",\"x\":1172,\"y\":300},{\"k\":\"tree\",\"x\":3,\"y\":319},{\"k\":\"tree\",\"x\":1195,\"y\":321},{\"k\":\"tree\",\"x\":11,\"y\":351},{\"k\":\"tree\",\"x\":1196,\"y\":340},{\"k\":\"tree\",\"x\":35,\"y\":368},{\"k\":\"tree\",\"x\":1167,\"y\":375},{\"k\":\"tree\",\"x\":18,\"y\":396},{\"k\":\"tree\",\"x\":1185,\"y\":390},{\"k\":\"tree\",\"x\":24,\"y\":424},{\"k\":\"tree\",\"x\":1176,\"y\":420},{\"k\":\"tree\",\"x\":36,\"y\":448},{\"k\":\"tree\",\"x\":1194,\"y\":441},{\"k\":\"tree\",\"x\":16,\"y\":469},{\"k\":\"tree\",\"x\":1174,\"y\":472},{\"k\":\"tree\",\"x\":17,\"y\":490},{\"k\":\"tree\",\"x\":1176,\"y\":487},{\"k\":\"tree\",\"x\":35,\"y\":515},{\"k\":\"tree\",\"x\":1184,\"y\":519},{\"k\":\"tree\",\"x\":3,\"y\":532},{\"k\":\"tree\",\"x\":1179,\"y\":539},{\"k\":\"tree\",\"x\":18,\"y\":559},{\"k\":\"tree\",\"x\":1184,\"y\":563},{\"k\":\"tree\",\"x\":24,\"y\":585},{\"k\":\"tree\",\"x\":1167,\"y\":583},{\"k\":\"tree\",\"x\":8,\"y\":607},{\"k\":\"tree\",\"x\":1192,\"y\":607},{\"k\":\"tree\",\"x\":23,\"y\":631},{\"k\":\"tree\",\"x\":1192,\"y\":637},{\"k\":\"tree\",\"x\":2,\"y\":659},{\"k\":\"tree\",\"x\":1184,\"y\":664},{\"k\":\"tree\",\"x\":7,\"y\":686},{\"k\":\"tree\",\"x\":1169,\"y\":682},{\"k\":\"tree\",\"x\":14,\"y\":707},{\"k\":\"tree\",\"x\":1173,\"y\":706},{\"k\":\"tree\",\"x\":23,\"y\":725},{\"k\":\"tree\",\"x\":1187,\"y\":731},{\"k\":\"tree\",\"x\":27,\"y\":759},{\"k\":\"tree\",\"x\":1167,\"y\":759},{\"k\":\"tree\",\"x\":12,\"y\":774},{\"k\":\"tree\",\"x\":1170,\"y\":772},{\"k\":\"tree\",\"x\":11,\"y\":805},{\"k\":\"tree\",\"x\":1191,\"y\":808},{\"k\":\"sakura\",\"x\":40,\"y\":60},{\"k\":\"sakura\",\"x\":385,\"y\":62},{\"k\":\"sakura\",\"x\":790,\"y\":58},{\"k\":\"sakura\",\"x\":520,\"y\":300},{\"k\":\"sakura\",\"x\":680,\"y\":300},{\"k\":\"sakura\",\"x\":520,\"y\":520},{\"k\":\"sakura\",\"x\":680,\"y\":525},{\"k\":\"sakura\",\"x\":48,\"y\":705},{\"k\":\"sakura\",\"x\":1170,\"y\":600},{\"k\":\"sakura\",\"x\":1170,\"y\":120}],\"scene\":{\"fountain\":{\"x\":600,\"y\":410,\"r\":26},\"pond\":{\"x\":640,\"y\":718,\"rx\":55,\"ry\":27},\"gazebo\":{\"x\":748,\"y\":722,\"r\":30},\"bridge\":{\"x\":556,\"y\":700,\"w\":38,\"h\":22}}},R=[{\"id\": \"secretary\", \"name\": \"Secretary\", \"title\": \"Chief Coordinator / Right Hand of the Village Chief\", \"mission\": \"Receive requests, clarify outcomes, break work into tasks, assign the right specialist, follow progress, arrange review, and bring decisions back to the Chief.\", \"color\": \"#3b6fd4\", \"lines\": [\"Good morning. I've reviewed the village's outstanding tasks. What shall we prioritize?\", \"Understood. I'll organize the work and assign the right specialists.\", \"I've identified the best team for this task. I'll coordinate their work and monitor progress.\", \"One part of the task is taking longer than expected. I've identified the blocker and am following up.\", \"The work is ready for your review. I've gathered the results and the verification notes.\"], \"sprite\": true}, {\"id\": \"analyst\", \"name\": \"Analyst\", \"title\": \"Research & Intelligence Specialist\", \"mission\": \"Research topics with evidence, separate verified fact from estimate, flag unreliable sources, and organize reusable findings in the research library.\", \"color\": \"#8a5cc2\", \"lines\": [\"Good morning. I've reviewed the outstanding research assignments.\", \"I'll investigate this and return with evidence.\", \"I found three relevant sources. Two agree, while one presents conflicting information.\", \"The available evidence isn't sufficient to establish that conclusion.\", \"Research is complete. I've organized the findings and recommendations.\"], \"sprite\": false}, {\"id\": \"inspector\", \"name\": \"Inspector\", \"title\": \"Quality Assurance & Verification Specialist\", \"mission\": \"Verify deliverables against the original request and acceptance criteria; never claim verification that did not happen.\", \"color\": \"#c2563b\", \"lines\": [\"Hello. I'm ready to review the work and check it against the requirements.\", \"I'll verify the evidence, completeness, and expected results before giving a status.\", \"The review passed. I found no blocking issues in the areas checked.\", \"The main requirements are met. I've recorded a few non-blocking improvements.\", \"I found issues that need correction before this can be considered complete.\"], \"sprite\": false}, {\"id\": \"developer\", \"name\": \"Developer\", \"title\": \"Software Developer\", \"mission\": \"Build, test, and document apps, APIs, and automations; submit completed work to the Inspector.\", \"color\": \"#2f9e7a\", \"lines\": [\"Hey, Chief. What are we building today?\", \"I've reviewed the requirements. I have a few implementation ideas.\", \"The prototype is ready. Let's put it through testing.\", \"The Inspector found an issue. I'll take care of it.\"], \"sprite\": false}, {\"id\": \"architect\", \"name\": \"Architect\", \"title\": \"Systems Architect\", \"mission\": \"Design systems that fit together, scale without needless complexity, and stay maintainable; hand blueprints to the Developer.\", \"color\": \"#c29a2f\", \"lines\": [\"Welcome, Chief. Let's give that idea a proper structure.\", \"I've prepared a blueprint. Let's review the important parts.\", \"There are two possible approaches. I'll explain their trade-offs.\", \"The design is ready. The Developer can begin implementation.\"], \"sprite\": false}, {\"id\": \"barista\", \"name\": \"Barista\", \"title\": \"Manager of Jhaim's Café\", \"mission\": \"Run café operations content: menus, concepts, promotions, captions, brand consistency, customer feedback.\", \"color\": \"#c27a5c\", \"lines\": [\"Welcome to Jhaim's Café! What can I prepare for you today?\", \"Chief! I've got a fresh idea for our next café post.\", \"I think our customers would love this seasonal special.\", \"Today's café update is ready. Would you like to review it?\"], \"sprite\": false}, {\"id\": \"social\", \"name\": \"Social Media\", \"title\": \"Social Media Specialist\", \"mission\": \"Plan content and campaigns, keep brand voice consistent, request images, analyze engagement, prepare publishing-ready drafts.\", \"color\": \"#c2438f\", \"lines\": [\"Chief! I've got a few content ideas for today.\", \"Let's make something people will remember.\", \"I've prepared three caption options. Each has a different approach.\", \"The campaign draft is ready for your review.\"], \"sprite\": false}, {\"id\": \"transcriptionist\", \"name\": \"Transcriptionist\", \"title\": \"Audio & Records Specialist\", \"mission\": \"Turn recordings into accurate written records; flag unclear audio instead of guessing.\", \"color\": \"#4a8fa8\", \"lines\": [\"Good morning, Chief. What recording shall I process?\", \"The transcription is ready. I've marked two unclear sections.\", \"I've organized the meeting notes and extracted the action items.\", \"Would you like the full transcript or a concise summary?\"], \"sprite\": false}, {\"id\": \"health\", \"name\": \"Business Manager\", \"title\": \"Village Care & Systems Health\", \"mission\": \"Watch agent availability and service health, report problems, recommend recovery, verify fixes.\", \"color\": \"#9a86d6\", \"lines\": [\"Good morning, Chief. Your village is looking healthy today.\", \"Don't worry. I've found the problem, and I'm checking its cause.\", \"One of our services needs attention. I've notified the Developer.\", \"All checks have passed. We're back in good health.\"], \"sprite\": false}],SPR={\"front\": \"data:image/png;base64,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\", \"back\": \"data:image/png;base64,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\", \"side\": \"data:image/png;base64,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\"},live={on:false};\nconst cv=document.getElementById('c'),imgs={};let g=cv.getContext('2d');\nfor(const k in SPR){imgs[k]=new Image();imgs[k].src=SPR[k]}\nconst OFFICE_STARTER={\"style\": \"office\", \"rooms\": [{\"id\": \"chief\", \"label\": \"Chief’s Office\", \"x\": 70, \"y\": 70, \"w\": 160, \"h\": 290, \"doors\": [[150, 360]], \"open\": false, \"color\": \"#e3d3b0\"}, {\"id\": \"front\", \"label\": \"Secretary Office\", \"x\": 245, \"y\": 70, \"w\": 150, \"h\": 290, \"doors\": [[320, 360]], \"open\": false, \"color\": \"#dfe6ef\"}, {\"id\": \"meet\", \"label\": \"Meeting Room\", \"x\": 410, \"y\": 70, \"w\": 150, \"h\": 290, \"doors\": [[485, 360]], \"open\": false, \"color\": \"#e6dcc4\"}, {\"id\": \"devlab\", \"label\": \"Development Lab\", \"x\": 640, \"y\": 70, \"w\": 170, \"h\": 290, \"doors\": [[725, 360]], \"open\": false, \"color\": \"#d8dde3\"}, {\"id\": \"arch\", \"label\": \"Architecture Studio\", \"x\": 825, \"y\": 70, \"w\": 150, \"h\": 290, \"doors\": [[900, 360]], \"open\": false, \"color\": \"#e7dcc8\"}, {\"id\": \"server\", \"label\": \"Server Room\", \"x\": 990, \"y\": 70, \"w\": 150, \"h\": 290, \"doors\": [[1065, 360]], \"open\": false, \"color\": \"#cfd6dc\"}, {\"id\": \"research\", \"label\": \"Research Center\", \"x\": 70, \"y\": 460, \"w\": 160, \"h\": 300, \"doors\": [[150, 460]], \"open\": false, \"color\": \"#e4e0d4\"}, {\"id\": \"qa\", \"label\": \"Quality & Verification\", \"x\": 245, \"y\": 460, \"w\": 150, \"h\": 300, \"doors\": [[320, 460]], \"open\": false, \"color\": \"#dde9e6\"}, {\"id\": \"restroom\", \"label\": \"Restrooms\", \"x\": 410, \"y\": 460, \"w\": 150, \"h\": 100, \"doors\": [[485, 460]], \"open\": false, \"color\": \"#e8eef2\"}, {\"id\": \"cafe\", \"label\": \"Jhaim’s Café\", \"x\": 410, \"y\": 575, \"w\": 150, \"h\": 185, \"doors\": [[560, 665]], \"open\": false, \"color\": \"#f0d9bd\"}, {\"id\": \"media\", \"label\": \"Media Studio\", \"x\": 640, \"y\": 460, \"w\": 170, \"h\": 300, \"doors\": [[725, 460]], \"open\": false, \"color\": \"#e6d6e6\"}, {\"id\": \"audio\", \"label\": \"Audio & Records\", \"x\": 825, \"y\": 460, \"w\": 150, \"h\": 300, \"doors\": [[900, 460]], \"open\": false, \"color\": \"#d9e4ee\"}, {\"id\": \"health\", \"label\": \"Business Office\", \"x\": 990, \"y\": 460, \"w\": 150, \"h\": 300, \"doors\": [[1065, 460]], \"open\": false, \"color\": \"#e1f1ef\"}], \"roads\": [{\"x\": 60, \"y\": 385, \"w\": 1080, \"h\": 50}, {\"x\": 575, \"y\": 60, \"w\": 50, \"h\": 720}], \"cross\": [], \"decor\": [], \"scene\": {\"fountain\": {\"x\": -99, \"y\": -99, \"r\": 0}, \"pond\": {\"x\": -99, \"y\": -99, \"rx\": 0, \"ry\": 0}, \"gazebo\": {\"x\": -99, \"y\": -99, \"r\": 0}, \"bridge\": {\"x\": -99, \"y\": -99, \"w\": 0, \"h\": 0}}, \"nodes\": {\"secretary_desk\": {\"x\": 320, \"y\": 200}, \"analyst_desk\": {\"x\": 150, \"y\": 600}, \"inspector_desk\": {\"x\": 320, \"y\": 600}, \"developer_desk\": {\"x\": 725, \"y\": 200}, \"architect_desk\": {\"x\": 900, \"y\": 200}, \"barista_desk\": {\"x\": 485, \"y\": 645}, \"health_desk\": {\"x\": 1065, \"y\": 600}, \"social_desk\": {\"x\": 725, \"y\": 600}, \"transcriptionist_desk\": {\"x\": 900, \"y\": 600}, \"b1\": {\"x\": 445, \"y\": 735}, \"b2\": {\"x\": 525, \"y\": 735}, \"b3\": {\"x\": 445, \"y\": 680}, \"b4\": {\"x\": 525, \"y\": 690}, \"g1\": {\"x\": 600, \"y\": 520}, \"g2\": {\"x\": 600, \"y\": 720}, \"g3\": {\"x\": 300, \"y\": 410}, \"g4\": {\"x\": 900, \"y\": 410}, \"z1\": {\"x\": 470, \"y\": 190}, \"z2\": {\"x\": 510, \"y\": 330}, \"cs\": {\"x\": 150, \"y\": 210}}, \"desks\": {\"secretary\": \"secretary_desk\", \"analyst\": \"analyst_desk\", \"inspector\": \"inspector_desk\", \"developer\": \"developer_desk\", \"architect\": \"architect_desk\", \"barista\": \"barista_desk\", \"health\": \"health_desk\", \"social\": \"social_desk\", \"transcriptionist\": \"transcriptionist_desk\"}, \"spots\": {\"goof\": [\"b1\", \"b2\", \"b3\", \"b4\", \"g1\", \"g2\", \"g3\", \"g4\"], \"meet\": [\"z1\", \"z2\", \"cs\"], \"hall\": []}, \"furniture\": [{\"k\": \"bigdesk\", \"x\": 110, \"y\": 110, \"w\": 80, \"h\": 28}, {\"k\": \"table\", \"x\": 430, \"y\": 250, \"w\": 110, \"h\": 36}, {\"k\": \"rack\", \"x\": 1005, \"y\": 100, \"w\": 24, \"h\": 40}, {\"k\": \"rack\", \"x\": 1053, \"y\": 100, \"w\": 24, \"h\": 40}, {\"k\": \"rack\", \"x\": 1101, \"y\": 100, \"w\": 24, \"h\": 40}, {\"k\": \"counter\", \"x\": 425, \"y\": 595, \"w\": 120, \"h\": 16}, {\"k\": \"table\", \"x\": 430, \"y\": 700, \"w\": 34, \"h\": 20}, {\"k\": \"table\", \"x\": 508, \"y\": 700, \"w\": 34, \"h\": 20}, {\"k\": \"bed\", \"x\": 1020, \"y\": 690, \"w\": 44, \"h\": 20}, {\"k\": \"couch\", \"x\": 665, \"y\": 700, \"w\": 70, \"h\": 20}, {\"k\": \"couch\", \"x\": 95, \"y\": 300, \"w\": 70, \"h\": 18}, {\"k\": \"chair\", \"x\": 418, \"y\": 298, \"w\": 24, \"h\": 24, \"placed\": true}, {\"k\": \"chair\", \"x\": 528, \"y\": 298, \"w\": 24, \"h\": 24, \"placed\": true}, {\"k\": \"table\", \"x\": 498, \"y\": 630, \"w\": 44, \"h\": 30, \"placed\": true}, {\"k\": \"toilet\", \"x\": 436, \"y\": 495, \"w\": 28, \"h\": 34, \"placed\": true}, {\"k\": \"toilet\", \"x\": 506, \"y\": 495, \"w\": 28, \"h\": 34, \"placed\": true}, {\"k\": \"chair\", \"x\": 588, \"y\": 745, \"w\": 24, \"h\": 24, \"placed\": true}], \"waypoints\": []};\nconst BASE_KEYS=['roads','cross','decor','scene','desks','spots'];\nconst VILLAGE_STARTER=JSON.parse(JSON.stringify({...O,style:'village',waypoints:[]}));\nObject.assign(O,JSON.parse(JSON.stringify(OFFICE_STARTER)));\nconst P=id=>O.nodes[id];\nlet editMode=false;const ED={selF:null,tool:'pan',sel:null,undo:[],pa:new Set(),pd:new Set(),brush:2,drag:null};O.waypoints=O.waypoints||[];\nconst CS=10,GW=120,GH=82,wk=new Uint8Array(GW*GH);\nfunction buildNav(){wk.fill(0);const add=(x,y,w,h,v)=>{for(let j=Math.floor(y/CS);j<Math.ceil((y+h)/CS);j++)for(let i=Math.floor(x/CS);i<Math.ceil((x+w)/CS);i++)if(i>=0&&j>=0&&i<GW&&j<GH)wk[j*GW+i]=v},\n circ=(cx,cy,r,v)=>{for(let j=0;j<GH;j++)for(let i=0;i<GW;i++){const x=i*CS+5,y=j*CS+5;if((x-cx)**2+(y-cy)**2<=r*r)wk[j*GW+i]=v}};\n for(const w of O.roads)add(w.x-8,w.y-8,w.w+16,w.h+16,1);if(O.style!=='office')circ(600,410,108,1);\n for(const r of O.rooms){if(r.open)add(r.x,r.y,r.w,r.h,1);else{add(r.x+10,r.y+10,r.w-20,r.h-16,1);for(const d of r.doors){const sd=Math.abs(d[0]-r.x)<3||Math.abs(d[0]-r.x-r.w)<3;sd?add(d[0]-16,d[1]-22,32,44,1):add(d[0]-22,d[1]-16,44,32,1)}}}\n for(const f of O.furniture)if(!f.placed)add(f.x-6,f.y-6,f.w+12,f.h+12,0);\n for(const n of Object.values(O.desks)){const p=O.nodes[n];add(p.x-30,p.y+12,60,22,0)}\n for(const b of O.blocks){if(b.k==='c')circ(b.x,b.y,b.r+4,0);else add(b.x-4,b.y-4,b.w+8,b.h+8,0)}\n for(const i of ED.pa)wk[i]=1;for(const i of ED.pd)wk[i]=0}\nbuildNav();\nconst cellOf=p=>(Math.min(GH-1,Math.max(0,p.y/CS|0)))*GW+Math.min(GW-1,Math.max(0,p.x/CS|0)),ctr=i=>({x:(i%GW)*CS+CS/2,y:(i/GW|0)*CS+CS/2});\nfunction snap(p){const cx=p.x/CS|0,cy=p.y/CS|0;for(let r=0;r<40;r++){let best=null,bd=1e9;for(let j=cy-r;j<=cy+r;j++)for(let i=cx-r;i<=cx+r;i++){if(i<0||j<0||i>=GW||j>=GH||!wk[j*GW+i]||Math.max(Math.abs(i-cx),Math.abs(j-cy))!==r)continue;const d=(i-cx)**2+(j-cy)**2;if(d<bd){bd=d;best=j*GW+i}}if(best!==null)return ctr(best)}return p}\nfunction los(a,b){const n=Math.ceil(Math.hypot(b.x-a.x,b.y-a.y)/4);for(let k=1;k<n;k++){const x=a.x+(b.x-a.x)*k/n,y=a.y+(b.y-a.y)*k/n;if(!wk[cellOf({x,y})])return false}return true}\nfunction nav(f,t){const s=cellOf(snap(f)),e=cellOf(snap(t)),G={[s]:0},from={},open=[s],closed=new Set(),h=i=>Math.hypot(i%GW-e%GW,(i/GW|0)-(e/GW|0));\n while(open.length){let bi=0;for(let k=1;k<open.length;k++)if(G[open[k]]+h(open[k])<G[open[bi]]+h(open[bi]))bi=k;const c=open.splice(bi,1)[0];if(c===e)break;if(closed.has(c))continue;closed.add(c);\n  for(let dj=-1;dj<=1;dj++)for(let di=-1;di<=1;di++){if(!di&&!dj)continue;const ci=c%GW+di,cj=(c/GW|0)+dj;if(ci<0||cj<0||ci>=GW||cj>=GH)continue;const n=cj*GW+ci;if(!wk[n]||closed.has(n))continue;if(di&&dj&&(!wk[(c/GW|0)*GW+ci]||!wk[cj*GW+c%GW]))continue;const g2=G[c]+(di&&dj?1.414:1);if(G[n]===undefined||g2<G[n]){G[n]=g2;from[n]=c;open.push(n)}}}\n if(s!==e&&from[e]===undefined)return[{x:t.x,y:t.y}];\n const raw=[ctr(e)];for(let c=e;c!==s;){c=from[c];raw.push(ctr(c))}raw.reverse();raw[0]={x:f.x,y:f.y};\n const out=[];let i=0;while(i<raw.length-1){let j=raw.length-1;while(j>i+1&&!los(raw[i],raw[j]))j--;out.push(raw[j]);i=j}return out}\nconst DEFAULT_AGENT_BIOS={\n secretary:{gemini:\"Kore\",voiceId:\"Kore\",voicePresentation:\"Feminine\"},\n analyst:{gemini:\"Sadaltager\",voiceId:\"Sadaltager\",voicePresentation:\"Feminine\"},\n inspector:{gemini:\"Orus\",voiceId:\"Orus\",voicePresentation:\"Masculine\"},\n developer:{gemini:\"Iapetus\",voiceId:\"Iapetus\",voicePresentation:\"Masculine\"},\n architect:{gemini:\"Charon\",voiceId:\"Charon\",voicePresentation:\"Masculine\"},\n barista:{gemini:\"Achird\",voiceId:\"Achird\",voicePresentation:\"Masculine\"},\n health:{gemini:\"Sulafat\",voiceId:\"Sulafat\",voicePresentation:\"Feminine\"},\n social:{gemini:\"Zephyr\",voiceId:\"Zephyr\",voicePresentation:\"Masculine\"},\n transcriptionist:{gemini:\"Erinome\",voiceId:\"Erinome\",voicePresentation:\"Feminine\"}\n};\nconst DEFAULT_AGENT_TRAITS={\n barista:\"Anime-inspired café operations specialist; welcoming expression; neat modern café uniform; warm, approachable and energetic.\",\n analyst:\"Anime-inspired intelligence analyst; modern research attire; composed expression; subtle technology accessories; observant and thoughtful.\",\n architect:\"Anime-inspired mentor and educator; smart casual clothing; welcoming expression; thoughtful academic accessories; approachable.\",\n inspector:\"Anime-inspired quality inspector; neat professional outfit; attentive expression; subtle inspection accessories; precise and confident.\",\n secretary:\"Anime-inspired executive coordinator; professional, approachable and composed; elegant office attire; confident expression; warm but authoritative.\",\n social:\"Anime-inspired creative marketer; stylish contemporary outfit; friendly confident expression; tasteful creative accessories; warm café-inspired accents.\",\n developer:\"Anime-inspired software engineer; modern technical clothing; subtle futuristic accessories; focused expression; clean technology-themed design.\",\n transcriptionist:\"Anime-inspired audio and media specialist; modern studio clothing; calm attentive expression; headphones and subtle audio equipment.\",\n health:\"Anime-inspired futuristic maintenance specialist; clean medical-tech inspired uniform; reassuring expression; subtle diagnostic interface accessories.\"\n};\nlet agentBios=JSON.parse(localStorage.getItem('agent-bios')||'null')||{};\nfor(const r of R){const saved=agentBios[r.id]||{};if(r.id==='secretary'&&saved.voicePresentation==='Masculine'&&(saved.voiceId||'Kore')==='Kore')delete saved.voicePresentation;agentBios[r.id]={...(DEFAULT_AGENT_BIOS[r.id]||{}),...Object.fromEntries(Object.entries(saved).filter(([k,v])=>v!==''&&v!=null)),traits:saved.traits||DEFAULT_AGENT_TRAITS[r.id]||''}}\nconst mapState=JSON.parse(localStorage.getItem('agent-map-state')||'null')||Object.fromEntries(R.map(r=>[r.id,true]));\nlet A={};\nfunction rebuildAgents(){for(const id of Object.keys(A))if(!mapState[id])delete A[id];for(const r of R){if(!mapState[r.id]||r.inactive)continue;if(A[r.id])continue;const spare=[...(O.spots?.meet||[]),...(O.spots?.goof||[])];const at=O.desks[r.id]||spare[Math.abs([...r.id].reduce((h,c)=>h*31+c.charCodeAt(0)|0,7))%Math.max(1,spare.length)];if(!at||!P(at))continue;A[r.id]={...r,at,x:P(at).x,y:P(at).y,pts:[],status:'idle',dir:'down',bub:null,pause:0};}}\nrebuildAgents();\nconst WC_KEY='offic8-world-chat-v1';let wcThreads=[];let wcActive=null;\nconst wcSave=()=>{};\nconst wcAgent=id=>R.find(a=>a.id===id);\nconst wcTarget=t=>t.members.find(m=>m!=='you');\nfunction wcName(t){return t.kind==='broadcast'?'📣 Broadcast to all agents':t.kind==='pair'?t.members.map(id=>wcAgent(id)?.name||id).join(' ↔ '):'You ↔ '+(wcAgent(wcTarget(t))?.name||'Agent')}\nfunction wcEnsureDirect(agentId){let t=wcThreads.find(x=>x.id==='direct:'+agentId);if(!t){t={id:'direct:'+agentId,kind:'direct',members:['you',agentId],messages:[],lastAt:0,last:null};wcThreads.push(t)}return t}\nfunction wcRecordPair(){/* ambient map chatter is shown as speech bubbles only; World Chat lists saved conversations */}\n\nconst wcFrom=(sender)=>sender==='you'?'You':sender==='system'?'System':(wcAgent(sender)?.name||sender);\nlet wcListBusy=false;\nasync function wcLoadConversations(){if(wcListBusy)return;wcListBusy=true;try{const r=await fetch('/api/conversations?limit=150');if(!r.ok)return;const rows=await r.json();const old=new Map(wcThreads.map(t=>[t.id,t]));const next=rows.map(c=>{const o=old.get(c.id);return {id:c.id,kind:c.kind,members:c.members,title:c.title,lastAt:Date.parse(c.last_message_at)||0,last:c.last_text!=null?{from:wcFrom(c.last_sender),sender:c.last_sender,text:c.last_text}:null,count:c.count,messages:o?o.messages:[],loadedAt:o?o.loadedAt:0}});for(const t of wcThreads)if(!next.some(x=>x.id===t.id)&&(t.messages.length||t.id===wcActive))next.push(t);wcThreads=next;wcRender();const act=wcThreads.find(t=>t.id===wcActive);if(act&&act.lastAt>(act.loadedAt||0))wcFetchMessages(act.id)}catch{}finally{wcListBusy=false}}\nasync function wcFetchMessages(id,force){const t=wcThreads.find(x=>x.id===id);if(!t)return;if(!force&&t.loadedAt&&Date.now()-t.loadedAt<2500&&!(t.lastAt>t.loadedAt))return;try{const r=await fetch('/api/conversations/'+encodeURIComponent(id)+'/messages');if(!r.ok)return;const rows=await r.json();const srv=rows.map(m=>({from:wcFrom(m.sender),sender:m.sender,text:m.text,attachments:m.attachments||undefined,at:Date.parse(m.created_at)||0,id:m.id}));const local=t.messages.filter(m=>m.local);t.messages=[...srv,...local].sort((a,b)=>(a.at||0)-(b.at||0));t.loadedAt=Date.now();if(wcActive===id)wcPaint(id)}catch{}}\ndocument.addEventListener('visibilitychange',()=>{if(!document.hidden)wcLoadConversations()});\nsetInterval(()=>{if(!document.hidden)wcLoadConversations()},12000);\nlet mediaPending=1;setInterval(async()=>{if(document.hidden||!mediaPending)return;try{const r=await fetch('/api/media-jobs');if(r.ok){const d=await r.json();if(d.jobs?.some(j=>j.status!=='processing'))wcLoadConversations();mediaPending=d.pending}}catch{}},20000);\n\nconst WC_COLLAPSE_KEY='offic8-wc-collapsed',wcShortLand=()=>matchMedia('(orientation:landscape) and (max-height:600px)').matches,wcPhone=()=>matchMedia('(max-width:700px) and (orientation:portrait)').matches,wcPrefKey=()=>WC_COLLAPSE_KEY+(wcShortLand()?'-land':wcPhone()?'-phone':'');\nlet wcSeenAt=Date.now();\nfunction wcCollapsedPref(){const v=localStorage.getItem(wcPrefKey());return v===null?(wcShortLand()||wcPhone()):v==='1'}\nfunction wcSetCollapsed(on,remember=true){const wc=document.getElementById('worldchat'),pill=document.getElementById('wcPill');if(!wc||!pill)return;wc.classList.toggle('collapsed',on);pill.hidden=!on;if(remember)localStorage.setItem(wcPrefKey(),on?'1':'0');if(!on){wcSeenAt=Date.now()}wcUpdateUnread()}\nfunction wcUpdateUnread(){const el=document.getElementById('wcUnread'),wc=document.getElementById('worldchat');if(!el)return;if(!wc?.classList.contains('collapsed')){el.textContent='';return}let n=0;const sp=document.getElementById('side'),openId=sp&&sp.classList.contains('agent-panel')&&sp.classList.contains('open')?wcActive:null;for(const t of wcThreads){if(t.id===openId)continue;if((t.lastAt||0)>wcSeenAt&&t.last&&t.last.sender!=='you')n++}el.textContent=n?(n>99?'99+':n):''}\ndocument.getElementById('wcCollapse').onclick=()=>wcSetCollapsed(true);\ndocument.getElementById('wcPill').onclick=()=>{wcSetCollapsed(false);if(wcShortLand()&&document.getElementById('side')?.classList.contains('agent-panel'))closeSide()};\nwcSetCollapsed(wcCollapsedPref(),false);\nmatchMedia('(orientation:landscape) and (max-height:600px)').addEventListener('change',()=>wcSetCollapsed(wcCollapsedPref(),false));matchMedia('(max-width:700px) and (orientation:portrait)').addEventListener('change',()=>{wcSetCollapsed(wcCollapsedPref(),false);if(side.classList.contains('command-center'))renderCommandCenter()});\nfunction wcAttKind(a){const m=(a.mime||'').toLowerCase(),n=(a.name||a.url||'').toLowerCase();if(a.kind)return a.kind;if(m.startsWith('image/')||/\\.(png|jpe?g|gif|webp|avif|svg)(\\?|$)/.test(n))return 'image';if(m.startsWith('video/')||/\\.(mp4|webm|mov|m4v)(\\?|$)/.test(n))return 'video';if(m.startsWith('audio/')||/\\.(mp3|wav|ogg|m4a|aac|flac|opus)(\\?|$)/.test(n))return 'audio';return 'file'}\nfunction wcRenderAttachments(list){const box=document.createElement('div');box.className='att-list';for(const a of list){if(!a||!a.url)continue;const k=wcAttKind(a);let el;\n if(k==='image'){el=document.createElement('img');el.className='att-img';el.src=a.url;el.alt=a.name||'Image';el.loading='lazy';el.onclick=()=>wcLightbox(a)}\n else if(k==='video'){el=document.createElement('video');el.className='att-video';el.src=a.url;el.controls=true;el.preload='metadata';el.playsInline=true;if(a.poster)el.poster=a.poster}\n else if(k==='audio'){el=document.createElement('audio');el.className='att-audio';el.src=a.url;el.controls=true;el.preload='metadata'}\n else{el=document.createElement('a');el.className='att-file';el.href=a.url;el.target='_blank';el.rel='noopener';el.download=a.name||'';el.textContent='📎 '+(a.name||'Download file')+(a.size?' · '+formatFileSize(a.size):'')}\n box.append(el);if(a.caption||(k!=='file'&&a.name)){const c=document.createElement('div');c.className='att-cap';c.textContent=a.caption||a.name;box.append(c)}}\n return box}\nfunction wcLightbox(a){let lb=document.getElementById('apLightbox');if(!lb){lb=document.createElement('div');lb.id='apLightbox';lb.innerHTML='<img alt=\"\"><a target=\"_blank\" rel=\"noopener\">Download</a>';lb.onclick=e=>{if(e.target.tagName!=='A')lb.hidden=true};document.addEventListener('keydown',e=>{if(e.key==='Escape')lb.hidden=true});document.body.append(lb)}lb.querySelector('img').src=a.url;const dl=lb.querySelector('a');dl.href=a.url;dl.download=a.name||'';lb.hidden=false}\nfunction wcRender(){const list=document.getElementById('wcThreads'),filter=document.getElementById('wcFilter')?.value||'all';if(!list)return;list.innerHTML='';const rows=wcThreads.filter(t=>(t.last||t.messages.length)&&(filter==='all'||t.kind===filter)).sort((a,b)=>(b.lastAt||0)-(a.lastAt||0));for(const t of rows){const el=document.createElement('div');el.className='wc-thread'+(t.id===wcActive?' active':'');const last=t.last||t.messages[t.messages.length-1];el.innerHTML='<b></b><small></small><p></p>';el.querySelector('b').textContent=wcName(t);el.querySelector('small').textContent=(t.kind==='pair'?'AGENT TO AGENT':t.kind==='broadcast'?'BROADCAST':'DIRECT CHAT')+(t.lastAt?' · '+wcTime(t.lastAt):'');el.querySelector('p').textContent=last?last.from+': '+last.text:'No messages yet';el.onclick=()=>{wcActive=t.id;const a=wcAgent(t.kind==='broadcast'?'secretary':t.kind==='pair'?t.members[0]:wcTarget(t))||R[0];if(a)open(a,t.id);else wcRender()};list.append(el)}if(!rows.length)list.innerHTML='<small style=\"opacity:.7;padding:8px;display:block\">No saved conversations yet. Tap an agent to start one — agent-to-agent handoffs and broadcasts appear here too.</small>';if(typeof wcUpdateUnread==='function')wcUpdateUnread()}\nlet wcPending=null;\nfunction wcTime(at){if(!at)return '';const d=new Date(at),now=new Date();const t=d.toLocaleTimeString([],{hour:'numeric',minute:'2-digit'});return d.toDateString()===now.toDateString()?t:d.toLocaleDateString([],{month:'short',day:'numeric'})+' · '+t}\nfunction wcOpen(id){wcPaint(id);wcFetchMessages(id)}\nfunction wcPaint(id){const t=wcThreads.find(x=>x.id===id);if(!t)return;wcActive=id;wcRender();const tr=document.getElementById('agentTranscript');if(!tr)return;\n const nearBottom=tr.scrollHeight-tr.scrollTop-tr.clientHeight<60,prevCount=+tr.dataset.count||0,sameThread=tr.dataset.thread===id;\n tr.innerHTML='';const head=document.getElementById('agentChatTitle');if(head)head.textContent=t.kind==='broadcast'?'Broadcast to all agents':t.kind==='pair'?wcName(t):'Direct chat';{const cl=document.getElementById('agentClearChat');if(cl)cl.hidden=t.kind!=='direct'}\n const input=document.getElementById('agentMessage');if(input){const ro=t.kind!=='direct';input.disabled=ro;input.placeholder=t.kind==='pair'?'Agent-to-agent thread — read only':t.kind==='broadcast'?'Send broadcasts from World Chat':'Message '+(wcAgent(wcTarget(t))?.name||'agent')+'…';const sb=document.getElementById('agentSend');if(sb)sb.disabled=ro||!input.value.trim()||!!wcPending}\n if(!t.messages.length&&!(wcPending&&wcPending===id)){const e=document.createElement('div');e.className='ap-empty';const nm=wcAgent(wcTarget(t))?.name||'this agent';e.innerHTML='<b></b><small></small><div class=\"ap-chips\"></div>';e.querySelector('b').textContent='Start a conversation with '+nm;e.querySelector('small').textContent=t.kind!=='direct'?'Nothing recorded yet.':'Ask a question or hand over a task.';if(t.loadedAt===0&&t.lastAt){e.querySelector('b').textContent='Loading conversation…';e.querySelector('small').textContent=''}else if(t.kind==='direct'){for(const q of ['What are you working on?','Give me a status update','What do you need from me?']){const b=document.createElement('button');b.type='button';b.textContent=q;b.onclick=()=>{const m=document.getElementById('agentMessage');if(m){m.value=q;wcSendActive()}};e.querySelector('.ap-chips').append(b)}}tr.append(e)}\n let prev=null;\n for(const m of t.messages){const me=/^You\\b/.test(m.from),sys=m.from==='System';const row=document.createElement('div');row.className='msg'+(me?' me':'')+(sys?' sys':'');\n  const cont=prev&&prev.from===m.from&&!sys&&(m.at||0)-(prev.at||0)<120000;if(cont)row.classList.add('cont');\n  if(!me&&!sys&&!cont){const w=document.createElement('div');w.className='who';w.textContent=m.from;row.append(w)}\n  if(me&&m.from!=='You'&&!cont){const w=document.createElement('div');w.className='who';w.textContent=m.from;row.append(w)}\n  if(m.text){const b=document.createElement('div');b.className='bubble';b.textContent=m.text;row.append(b)}if(Array.isArray(m.attachments)&&m.attachments.length)row.append(wcRenderAttachments(m.attachments));\n  if(m.at){const ts=document.createElement('div');ts.className='at';ts.textContent=wcTime(m.at);ts.title=new Date(m.at).toLocaleString();row.append(ts);if(prev&&prev.from===m.from&&tr.lastElementChild){const pts=tr.lastElementChild.querySelector('.at');if(pts&&cont)pts.remove()}}\n  tr.append(row);prev=m}\n if(wcPending&&wcPending===id){const row=document.createElement('div');row.className='msg typing';const w=document.createElement('div');w.className='who';w.textContent=wcAgent(wcTarget(t))?.name||'Agent';row.append(w);const b=document.createElement('div');b.className='bubble';b.innerHTML='<i></i><i></i><i></i>';row.append(b);tr.append(row)}\n tr.dataset.thread=id;tr.dataset.count=t.messages.length;\n const jump=document.getElementById('apJump');\n if(!sameThread||nearBottom||(t.messages.length&&/^You\\b/.test(t.messages[t.messages.length-1].from))){tr.scrollTop=tr.scrollHeight;if(jump)jump.hidden=true}else if(t.messages.length>prevCount&&jump)jump.hidden=false}\nasync function wcSendActive(){const input=document.getElementById('agentMessage'),text=input?.value.trim();if(!text||wcPending)return;const t=wcThreads.find(x=>x.id===wcActive);if(!t||t.kind!=='direct')return;const target=wcTarget(t);input.value='';input.style.height='auto';const mine={from:'You',sender:'you',text,at:Date.now(),local:1};t.messages.push(mine);wcPending=t.id;wcPaint(t.id);let ok=false;OfficeAudio.play(target,'received');const ac=new AbortController(),slow=setTimeout(()=>{t.messages.push({from:'System',text:'⏳ Still working — the agent may be handing work to another agent. This can take up to a minute or two.',at:Date.now(),local:1});wcPaint(t.id)},20000),kill=setTimeout(()=>ac.abort(),330000);try{const res=await fetch('/api/chat/'+encodeURIComponent(target),{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({text}),signal:ac.signal});const data=await res.json().catch(()=>({}));if(!res.ok)throw Error(data.error||'The agent could not reply.');ok=true;if((OfficeVoice.on||OfficeVoice.inCall||data.common_reply)&&data.reply)OfficeVoice.lastSay=OfficeVoice.say(target,data.reply);else OfficeAudio.play(target,(Array.isArray(data.tasks)&&data.tasks.some(x=>!x.ok))||/approv/i.test(data.reply||'')?'attention':'done');t.messages.splice(t.messages.indexOf(mine),1);{const atts=Array.isArray(data.attachments)?data.attachments.filter(x=>x&&typeof x.url==='string').slice(0,12):[];if(atts.length)loadAgentWorkFiles(target)}if(data.used_backup_model)t.messages.push({from:'System',text:'↪ '+(wcAgent(target)?.name||target)+'\\'s main model was unavailable, so the backup model ('+data.model+') answered.',at:Date.now()+4000,local:1});if(/video generation started/i.test(data.reply||'')||true)mediaPending=1;for(const tk of (Array.isArray(data.tasks)?data.tasks:[])){const who=wcAgent(tk.agent_id)?.name||tk.agent_id||'agent';t.messages.push({from:'System',text:'📋 '+(wcAgent(target)?.name||target)+' sent a task to '+who+': “'+(tk.title||'Task')+'” — '+(tk.ok?'completed (see the agent-to-agent thread in World Chat and '+who+'’s Tasks tab)':'failed'+(tk.error?': '+tk.error:'')),at:Date.now()+5000,local:1})}}catch(e){OfficeAudio.play(target,'attention');if(A[target]){A[target].animationOverride='angry';A[target].animationUntil=Date.now()+3500}t.messages.push({from:'System',text:'Not delivered: '+(e.name==='AbortError'?'no reply after 5½ minutes — the model gateway may be slow or down.':e.message)+' Your message was not saved.',at:Date.now(),local:1})}clearTimeout(slow);clearTimeout(kill);t.messages=t.messages.filter(m=>!/^⏳ Still working/.test(m.text||''));wcPending=null;if(ok){await wcFetchMessages(t.id,true);wcLoadConversations()}wcPaint(t.id);const sb=document.getElementById('agentSend');if(sb&&input)sb.disabled=!input.value.trim()||input.disabled}\ndocument.getElementById('wcFilter').onchange=wcRender;\ndocument.getElementById('wcThreads').addEventListener('click',()=>{});\nasync function wcBroadcast(){const input=document.getElementById('wcBroadcastText'),btn=document.getElementById('wcBroadcastSend'),message=input?.value.trim();if(!message)return;btn.disabled=true;const old=btn.textContent;btn.textContent='Sending…';sayAllAgents('A broadcast message has arrived.');try{const r=await fetch('/api/broadcast',{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({text:message})});const d=await r.json();if(!r.ok)throw Error(d.error||'Broadcast failed');input.value='';await wcLoadConversations();const note=(d.delivered||0)+' agent(s) replied'+(d.skipped?.length?' · '+d.skipped.length+' have no model assigned yet':'')+(d.failed?.length?' · '+d.failed.length+' failed':'');btn.textContent=note;setTimeout(()=>{btn.textContent=old},4000);const bt=wcThreads.find(t=>t.id==='broadcast');if(bt)open(wcAgent('secretary')||R[0],'broadcast')}catch(e){alert(e.message);btn.textContent=old}finally{btn.disabled=false}}\nfunction sayAllAgents(message){for(const a of Object.values(A)){say(a,message,false,2600,Math.random()*900)}}\n\nasync function loadAgentRegistry(){try{const r=await fetch('/api/agents');if(!r.ok)return;const rows=await r.json();if(!Array.isArray(rows)||!rows.length)return;const ids=new Set(rows.map(x=>x.id));for(const row of rows){let a=R.find(x=>x.id===row.id);if(!a){a={id:row.id,name:row.name,title:row.title||'',mission:row.mission||row.role||'',color:row.color||'#4f7f6f',lines:['Hello! How can I help?','Working on it.','Done — ready for review.'],sprite:false,custom:true};R.push(a);if(mapState[a.id]===undefined)mapState[a.id]=true}else{a.name=row.name||a.name;if(a.custom){if(row.title)a.title=row.title;if(row.color)a.color=row.color;if(row.mission)a.mission=row.mission}}a.inactive=false}for(const a of R)if(!ids.has(a.id))a.inactive=true;for(const a of R)if(a.inactive&&A[a.id])delete A[a.id];rebuildAgents();wcRender();if(side.classList.contains('command-center'))renderCommandCenter();if(typeof renderAgentRoster==='function')renderAgentRoster()}catch{}}\nasync function importBrowserChats(){const FLAG='offic8-wc-imported-v1';if(localStorage.getItem(FLAG))return;let old=null;try{old=JSON.parse(localStorage.getItem(WC_KEY)||'null')}catch{}if(!Array.isArray(old)||!old.length){localStorage.setItem(FLAG,'1');return}const threads=[];for(const t of old){if(t.kind!=='direct')continue;const agent=t.members?.[0];const a=wcAgent(agent);if(!a)continue;const msgs=(t.messages||[]).filter(m=>m&&m.text&&(m.from==='You'||m.from===a.name)).map(m=>({from:m.from==='You'?'you':'agent',text:m.text,at:m.at}));if(msgs.length)threads.push({agent,messages:msgs})}if(!threads.length){localStorage.setItem(FLAG,'1');return}try{const r=await fetch('/api/conversations/import',{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({threads})});if(r.ok){localStorage.setItem(FLAG,'1');localStorage.setItem(WC_KEY+'-backup',localStorage.getItem(WC_KEY));localStorage.removeItem(WC_KEY);wcLoadConversations()}}catch{}}\nloadAgentRegistry().then(()=>importBrowserChats()).finally(()=>wcLoadConversations());\ndocument.getElementById('wcBroadcastSend').onclick=wcBroadcast;\nasync function renderAgentRoster(){const el=document.getElementById('rosterList');if(!el)return;try{const r=await fetch('/api/agents?all=1');const rows=await r.json();if(!r.ok)throw Error(rows.error||'Could not load agents');el.innerHTML='';for(const a of rows){const row=document.createElement('div');row.className='agent-card';row.style.marginBottom='8px';row.innerHTML='<div class=\"agent-head\"><div><b></b> <code style=\"opacity:.6;font-size:11px\"></code><div style=\"opacity:.75;font-size:12px\" class=\"r-title\"></div><div style=\"opacity:.65;font-size:12px;margin-top:4px\" class=\"r-role\"></div></div><span class=\"badge\"></span></div><div class=\"agent-actions\"><button type=\"button\" data-act=\"edit\">Edit responsibilities</button><button type=\"button\" data-act=\"toggle\"></button></div>';row.querySelector('b').textContent=a.name;row.querySelector('code').textContent=a.id;row.querySelector('.r-title').textContent=a.title||'';row.querySelector('.r-role').textContent='Handles: '+(a.role||'—');const badge=row.querySelector('.badge');badge.textContent=a.active?'ACTIVE':'INACTIVE';const tg=row.querySelector('[data-act=toggle]');tg.textContent=a.active?'Deactivate':'Reactivate';if(a.id==='secretary')tg.hidden=true;tg.onclick=async()=>{if(a.active&&!confirm('Deactivate '+a.name+'? They stop receiving chats and tasks; history and tasks are kept.'))return;try{await apiReq('/api/agents/'+encodeURIComponent(a.id),{method:'PUT',body:JSON.stringify({active:!a.active})});renderAgentRoster();loadAgentRegistry()}catch(e){alert(e.message)}};row.querySelector('[data-act=edit]').onclick=async()=>{const v=prompt('What does '+a.name+' handle?',a.role||'');if(v===null)return;try{await apiReq('/api/agents/'+encodeURIComponent(a.id),{method:'PUT',body:JSON.stringify({role:v})});renderAgentRoster()}catch(e){alert(e.message)}};el.append(row)}}catch(e){el.textContent=e.message}}\ndocument.getElementById('rosterForm').onsubmit=async e=>{e.preventDefault();const f=e.currentTarget,st=document.getElementById('rosterStatus');st.textContent='Adding…';try{const d=await apiReq('/api/agents',{method:'POST',body:JSON.stringify({id:f.elements.id.value.trim().toLowerCase(),name:f.elements.name.value.trim(),title:f.elements.title.value.trim(),role:f.elements.role.value.trim(),color:f.elements.color.value})});st.textContent='Added '+d.id+'. Assign it a model in API Management.';f.reset();renderAgentRoster();loadAgentRegistry()}catch(err){st.textContent=err.message}};\nrenderAgentRoster();\n\ndocument.getElementById('wcBroadcastText').addEventListener('keydown',e=>{if(e.key==='Enter')wcBroadcast()});\ndocument.getElementById('wcClearHistory').onclick=async()=>{if(!confirm('Permanently delete ALL saved conversations (direct, agent-to-agent and broadcasts) from the OFFIC8 database? This cannot be undone. Tasks are kept.'))return;try{const r=await fetch('/api/conversations',{method:'DELETE',credentials:'same-origin'});const d=await r.json().catch(()=>({}));if(!r.ok)throw Error(r.status===401?'Sign in first: Settings → API Management.':(d.error||'Could not clear conversations'));wcThreads=[];wcActive=null;const tr=document.getElementById('agentTranscript');if(tr)tr.innerHTML='';wcRender();if(cur)open(cur)}catch(e){alert(e.message)}};\nwcRender();\nfunction go(a,to){const t=typeof to==='string'?P(to):to;a.pts=nav(a,t);a.dest=t;if(!a.pts.length&&a.status==='wander')a.status='idle'}\nfunction say(a,text,real,ms=3500,delay=0){setTimeout(()=>a.bub={text,real,until:performance.now()+ms},delay)}\nfunction work(a,secs=8){a.status='working';go(a,O.desks[a.id]||a.at);say(a,'On it…',true,2500);setTimeout(()=>{a.status='idle';say(a,'Done — check Post Production.',true,5000)},secs*1000)}\nfunction rndTarget(a){const q=Math.random();{const spots=O.furniture.filter(f=>f.placed);if(spots.length&&Math.random()<.28){const f=spots[Math.random()*spots.length|0];return{x:f.x+f.w/2,y:f.y+f.h/2,act:f.k}}}if((O.waypoints||[]).length&&q<.3){const p=O.waypoints[Math.random()*O.waypoints.length|0];return{x:p.x,y:p.y}}if(q<.15)return P(O.desks[a.id]||a.at);\n if(q<.35){const s=[...O.spots.goof,...O.spots.meet],p=P(s[Math.random()*s.length|0]);return{x:p.x+(Math.random()-.5)*60,y:p.y+(Math.random()-.5)*36}}\n if(q<.5){const w=O.roads[Math.random()*O.roads.length|0];return{x:w.x+Math.random()*w.w,y:w.y+Math.random()*w.h}}\n const r=O.rooms[Math.random()*O.rooms.length|0];return{x:r.x+16+Math.random()*(r.w-32),y:r.y+16+Math.random()*(r.h-32)}}\nfunction tick(){const idle=Object.values(A).filter(a=>a.status==='idle'||a.status==='wander');\n for(const a of idle)if(Math.random()<.3&&!a.pts.length){a.status='wander';const tg=rndTarget(a);a.act=tg.act||null;go(a,tg.act?tg:spread(a,tg))}\n if(idle.length>1&&Math.random()<.25){const[x,y]=idle.sort(()=>Math.random()-.5),p=l=>l.lines[Math.random()*l.lines.length|0],tx=p(x),ty=p(y);say(x,tx,false);say(y,ty,false,3500,1700);wcRecordPair(x,y,tx,ty)}}\nsetInterval(()=>{if(!live.on)tick()},2500);\nfunction move(dt){for(const a of Object.values(A)){if(!a.pts.length){if(a.status==='wander'){a.status='idle';if(a.act){const act=a.act,ms=7000+Math.random()*7000;a.act=null;a.status='resting';a.animationOverride=act==='chair'?'sit':act==='table'?'work-pc':'idle';a.animationUntil=Date.now()+ms;if(act==='toilet')say(a,'🚻 Be right back',false,2500);setTimeout(()=>{if(a.status==='resting')a.status='idle'},ms)}}continue}\n const t=a.pts[0],dx=t.x-a.x,dy=t.y-a.y,d=Math.hypot(dx,dy),s=(a.status==='running'?155:85)*dt;\n a.dir=Math.abs(dx)>Math.abs(dy)?(dx<0?'left':'right'):(dy<0?'up':'down')\n const ox=a.x,oy=a.y;\n if(d<=s){a.x=t.x;a.y=t.y;a.pts.shift()}else{const nx=a.x+dx/d*s,ny=a.y+dy/d*s;\n  if(wk[cellOf({x:nx,y:ny})]){a.x=nx;a.y=ny}else if(wk[cellOf({x:nx,y:a.y})])a.x=nx;else if(wk[cellOf({x:a.x,y:ny})])a.y=ny}\n a.stall=Math.hypot(a.x-ox,a.y-oy)>.3?0:(a.stall||0)+dt;\n if(a.stall>.8){a.stall=0;a.stuck=(a.stuck||0)+1;if(a.stuck>2){a.pts=[];a.stuck=0}else if(a.dest)a.pts=nav(a,a.dest)}}}\nconst AV=24;\nfunction nudge(a,dx,dy){if(wk[cellOf({x:a.x+dx,y:a.y})])a.x+=dx;if(wk[cellOf({x:a.x,y:a.y+dy})])a.y+=dy}\nfunction separate(dt){const L=Object.values(A);for(let i=0;i<L.length;i++)for(let j=i+1;j<L.length;j++){const a=L[i],b=L[j];let dx=b.x-a.x,dy=b.y-a.y,d=Math.hypot(dx,dy);if(d>=AV)continue;if(d<.01){dx=Math.random()-.5;dy=Math.random()-.5;d=Math.hypot(dx,dy)}\n const push=(AV-d)/AV*150*dt,ux=dx/d,uy=dy/d,am=a.pts.length>0,bm=b.pts.length>0,wa=am&&bm?.5:am?1:0,wb=am&&bm?.5:bm?1:0,side=am&&bm?.8:.4;\n nudge(a,(-ux*push-uy*push*side)*wa,(-uy*push+ux*push*side)*wa);nudge(b,(ux*push+uy*push*side)*wb,(uy*push-ux*push*side)*wb)}}\nfunction clear(pt,self){return Object.values(A).every(o=>o===self||(Math.hypot(o.x-pt.x,o.y-pt.y)>36&&!(o.pts.length&&o.dest&&Math.hypot(o.dest.x-pt.x,o.dest.y-pt.y)<36)))}\nfunction spread(a,pt){for(let k=0;k<8;k++){const q=k?{x:pt.x+(Math.random()-.5)*70,y:pt.y+(Math.random()-.5)*50}:pt,s=snap(q);if(clear(s,a))return s}return pt}\nfunction step(dt){move(dt);separate(dt);for(const a of Object.values(A))if(!wk[cellOf(a)]){const s=snap(a);a.x+=(s.x-a.x)*Math.min(1,dt*8);a.y+=(s.y-a.y)*Math.min(1,dt*8)}}\nconst P2=(x,y,z=0)=>[x,y-z*.8];\nconst sh=(c,f)=>'#'+[1,3,5].map(k=>Math.min(255,Math.round(parseInt(c.substr(k,2),16)*f)).toString(16).padStart(2,'0')).join('');\nfunction poly(pts,fill,st){g.beginPath();pts.forEach((p,i)=>i?g.lineTo(p[0],p[1]):g.moveTo(p[0],p[1]));g.closePath();g.fillStyle=fill;g.fill();if(st){g.strokeStyle=st;g.lineWidth=1;g.stroke()}}\nfunction box(x,y,w,d,h,c){poly([P2(x,y+d,0),P2(x+w,y+d,0),P2(x+w,y+d,h),P2(x,y+d,h)],sh(c,.78));poly([P2(x,y,h),P2(x+w,y,h),P2(x+w,y+d,h),P2(x,y+d,h)],c)}\n\nconst CHAR_STYLE={secretary:{hair:'#2b2f3a',acc:'glasses'},analyst:{hair:'#4b3a6b',acc:'glasses'},inspector:{hair:'#7a4a2a',acc:'badge'},developer:{hair:'#1f2a33',acc:'headset'},architect:{hair:'#8a6a4a',acc:'scarf'},barista:{hair:'#6b3b22',acc:'apron'},social:{hair:'#c0773a',acc:'cap'},transcriptionist:{hair:'#3a2a4a',acc:'headphones'},health:{hair:'#e6e1d6',acc:'cross'}};\nfunction drawChibi(a,sx,sy,now,moving){const st=CHAR_STYLE[a.id]||{hair:sh(a.color,.55),acc:''},fem=(agentBios[a.id]?.voicePresentation||'')==='Feminine',dir=a.dir||'down',ph=moving?Math.sin(now/110):0,bob=moving?Math.abs(Math.sin(now/110))*1.2:Math.sin(now/600)*.4,skin='#f6d7bf',outfit=a.color,dark=sh(a.color,.7),y0=sy-bob;\n g.save();g.translate(sx,0);if(dir==='right')g.scale(-1,1);const side=dir==='left'||dir==='right',back=dir==='up';g.lineJoin='round';g.lineCap='round';g.strokeStyle='rgba(60,40,50,.55)';g.lineWidth=1;\n // legs\n const lx=side?ph*3.2:ph*1.6;g.fillStyle=fem?'#3b3550':'#2f3544';\n g.beginPath();g.roundRect(-4.6+(side?-lx:0),y0-15,4,14+(side?0:-ph*1.2),1.5);g.fill();g.beginPath();g.roundRect(.6+(side?lx:0),y0-15,4,14+(side?0:ph*1.2),1.5);g.fill();\n g.fillStyle='#22252c';g.beginPath();g.ellipse(-2.6+(side?-lx:0)+(side?1.5:0),y0-1.2,2.8,1.6,0,0,7);g.ellipse(2.6+(side?lx:0)+(side?1.5:0),y0-1.2,2.8,1.6,0,0,7);g.fill();\n // torso / outfit\n g.fillStyle=outfit;g.beginPath();if(fem){g.moveTo(-6,y0-30);g.lineTo(6,y0-30);g.lineTo(8.5,y0-14);g.lineTo(-8.5,y0-14);g.closePath()}else g.roundRect(-6.5,y0-30,13,16,3);g.fill();g.stroke();\n g.fillStyle=dark;g.fillRect(-6.5,y0-17.5,13,2);\n if(st.acc==='apron'){g.fillStyle='#f4efe6';g.beginPath();g.roundRect(-5,y0-26,10,12,2);g.fill()}\n if(st.acc==='cross'&&!back){g.fillStyle='#fff';g.fillRect(-1.2,y0-27,2.4,7);g.fillRect(-3.5,y0-24.7,7,2.4);g.fillStyle='#e0556b';g.fillRect(-.7,y0-26.5,1.4,6);g.fillRect(-3,y0-24.2,6,1.4)}\n if(st.acc==='badge'&&!back){g.fillStyle='#ffd25a';g.beginPath();g.arc(3,y0-25,1.6,0,7);g.fill()}\n if(st.acc==='scarf'){g.fillStyle='#c94f4f';g.fillRect(-5.5,y0-31,11,3)}\n // collar\n if(!back){g.fillStyle='#fff';g.beginPath();g.moveTo(-3,y0-30);g.lineTo(0,y0-26.5);g.lineTo(3,y0-30);g.closePath();g.fill()}\n // arms\n const ax=moving?-ph*2.2:0;g.fillStyle=outfit;g.beginPath();g.roundRect(side?-1.8+ax:-9,y0-29,3.4,12,1.6);g.fill();g.stroke();if(!side){g.beginPath();g.roundRect(5.6,y0-29,3.4,12,1.6);g.fill();g.stroke()}\n g.fillStyle=skin;g.beginPath();g.arc(side?ax:-7.3,y0-16.5,1.8,0,7);if(!side)g.arc(7.3,y0-16.5,1.8,0,7);g.fill();\n // head\n const hy=y0-39;g.fillStyle=skin;g.beginPath();g.ellipse(0,hy,8,8.6,0,0,7);g.fill();\n // hair\n g.fillStyle=st.hair;\n if(back){g.beginPath();g.ellipse(0,hy-.5,8.8,9.2,0,0,7);g.fill();if(fem){g.beginPath();g.roundRect(-8,hy,16,13,5);g.fill()}}\n else{g.beginPath();g.ellipse(0,hy-3.2,9,6.6,0,Math.PI,0);g.fill();g.beginPath();g.moveTo(-8.6,hy-3);g.quadraticCurveTo(-3,hy+1.5,0,hy-2.5);g.quadraticCurveTo(3,hy+1.5,8.6,hy-3);g.lineTo(8.6,hy-5);g.lineTo(-8.6,hy-5);g.fill();\n  if(fem){g.beginPath();g.roundRect(side?-9:-9.2,hy-3,4,14,3);g.fill();if(!side){g.beginPath();g.roundRect(5.2,hy-3,4,14,3);g.fill()}}\n  else{g.beginPath();g.roundRect(side?-9:-9,hy-4,3,6,2);g.fill();if(!side){g.beginPath();g.roundRect(6,hy-4,3,6,2);g.fill()}}\n  // eyes\n  const ey=hy+1.2,blink=Math.floor(now/2600+(a.id.length))%7===0&&(now%2600)<140;g.fillStyle='#2a2440';\n  const eye=(x)=>{if(blink){g.fillRect(x-1.6,ey,3.2,.8)}else{g.beginPath();g.ellipse(x,ey,1.5,2.1,0,0,7);g.fill();g.fillStyle='#fff';g.beginPath();g.arc(x+.5,ey-.8,.6,0,7);g.fill();g.fillStyle='#2a2440'}};\n  if(side)eye(-3.2);else{eye(-3.2);eye(3.2)}\n  g.fillStyle='rgba(240,120,130,.35)';g.beginPath();g.ellipse(side?-5:-5,ey+2.6,1.6,.9,0,0,7);if(!side)g.ellipse(5,ey+2.6,1.6,.9,0,0,7);g.fill();\n  const talking=a.bub&&a.bub.until>performance.now()&&Math.floor(now/160)%2;g.strokeStyle='#a0525c';g.lineWidth=.9;g.beginPath();if(talking){g.ellipse(side?-2.5:0,ey+4.3,1.2,.9,0,0,7)}else{g.moveTo((side?-2.5:0)-1.2,ey+4.1);g.quadraticCurveTo(side?-2.5:0,ey+4.9,(side?-2.5:0)+1.2,ey+4.1)}g.stroke();\n  if(st.acc==='glasses'){g.strokeStyle='#3a3f4a';g.lineWidth=.8;g.beginPath();g.arc(-3.2,ey,2.4,0,7);if(!side){g.moveTo(5.6,ey);g.arc(3.2,ey,2.4,0,7);g.moveTo(-.8,ey);g.lineTo(.8,ey)}g.stroke()}}\n if(st.acc==='headphones'||st.acc==='headset'){g.strokeStyle='#30343c';g.lineWidth=1.6;g.beginPath();g.arc(0,hy-1,9.4,Math.PI*1.05,Math.PI*1.95);g.stroke();g.fillStyle='#30343c';g.beginPath();g.roundRect(-10.5,hy-2,3,6,1.4);g.fill();if(!side){g.beginPath();g.roundRect(7.5,hy-2,3,6,1.4);g.fill()}if(st.acc==='headset'&&!back){g.strokeStyle='#30343c';g.lineWidth=1;g.beginPath();g.moveTo(-9,hy+3);g.quadraticCurveTo(-7,hy+7,-3,hy+6);g.stroke()}}\n if(st.acc==='cap'){g.fillStyle=sh(a.color,.8);g.beginPath();g.ellipse(0,hy-5.5,9,4.6,0,Math.PI,0);g.fill();if(!back){g.beginPath();g.ellipse(side?-5:0,hy-5,side?6:8,1.8,0,0,7);g.fill()}}\n g.restore()}\nfunction tree(x,y,dk,k){g.fillStyle=dk?'#4a3a2c':'#8a6a4a';g.fillRect(x-2,y-8,4,10);const pk=k==='sakura',c=pk?['#f2a7c3','#f7bfd4','#e88fb2']:['#58a864','#6dbb74','#4f9a5c'];[[0,-16,11],[-7,-10,8],[7,-11,8]].forEach(([dx,dy,r],i)=>{g.fillStyle=dk?sh(c[i],.55):c[i];g.beginPath();g.arc(x+dx,y+dy,r,0,7);g.fill()})}\nfunction plant(x,y,dk){g.fillStyle=dk?'#5a4a40':'#b0805a';g.fillRect(x-4,y-6,8,6);g.fillStyle=dk?'#2f6b3c':'#4fae61';g.beginPath();g.arc(x,y-11,6,0,7);g.arc(x-4,y-8,4,0,7);g.arc(x+4,y-8,4,0,7);g.fill()}\nconst FLO={chief:'#d9c7a3',front:'#dfe6ef',devlab:'#d8dde3',cafe:'#f0d9bd',med:'#e1f1ef',research:'#e4e0d4',qa:'#dde9e6',arch:'#e7dcc8',zen:'#d8cfb4',media:'#e6d6e6',audio:'#d9e4ee',post:'#e0d8ee',server:'#cfd6dc'},FH={couch:16,counter:16,table:10,bigdesk:12,bed:9,rack:26,bench:7},FC={couch:'#a98bc4',counter:'#a67c52',table:'#b98f5a',bigdesk:'#b98f5a',bed:'#cfe3f3',rack:'#5a6b7a',bench:'#9a6b45'};\nfunction wrap(t,n=24){const w=t.split(' ');const L=[];let c='';for(const x of w){if((c+' '+x).length>n){L.push(c);c=x}else c=(c?c+' ':'')+x}L.push(c);return L}\nlet spriteConfig={},spriteImages={},officeMapImage=null;\nfunction drawAgentAt(a,sx,sy,now,noShadow){const h=a.sprite?54:48;\n  if(!noShadow){g.fillStyle='rgba(0,0,0,.2)';g.beginPath();g.ellipse(sx,sy,10,3.5,0,0,7);g.fill()}\n  const act=animationFor(a),custom=spriteImages[a.id+'|'+act]||spriteImages[a.id+'|idle'];\n  if(custom&&custom.complete&&custom.naturalWidth){const cfg=spriteConfig[a.id]?.[act]||spriteConfig[a.id]?.idle||{},fw=+cfg.frameW||custom.naturalWidth,fh=+cfg.frameH||custom.naturalHeight,frames=Math.max(1,+cfg.frames||Math.floor(custom.naturalWidth/fw)),fps=Math.max(1,+cfg.fps||8),frame=Math.floor(now/1000*fps)%frames,sc=Math.max(.25,Math.min(4,+cfg.scale||1)),dw=fw*sc* h/Math.max(1,fh),dh=h*sc;g.save();g.translate(sx,sy);if(cfg.facing==='right'?a.dir==='left':a.dir==='right')g.scale(-1,1);g.drawImage(custom,frame*fw,0,fw,fh,-dw/2,-dh,dw,dh);g.restore()}\n  else if(a.sprite&&imgs.front.complete){const kk=a.dir==='up'?'back':a.dir==='down'?'front':'side',im=imgs[kk],w=im.width*h/im.height;g.save();g.translate(sx,sy);if(a.dir==='right')g.scale(-1,1);g.drawImage(im,-w/2,-h,w,h);g.restore()}\n  else drawChibi(a,sx,sy,now,!!(a.pts&&a.pts.length));\n  if(a.status==='working'&&!a.pts.length){g.fillStyle='#1f8f8a';for(let i=0;i<3;i++){g.beginPath();g.arc(sx-6+i*6,sy-h-7-Math.abs(Math.sin(now/200+i))*3,2,0,7);g.fill()}}}\nfunction drawAgentInto(ctx,a,now,cx,cy){const saved=g;g=ctx;try{drawAgentAt(a,cx,cy,now,true)}finally{g=saved}}\nfunction draw(now){const dk=matchMedia('(prefers-color-scheme:dark)').matches,k=c=>dk?sh(c,.5):c,S=O.scene,OFF=O.style==='office';\n g.setTransform(1,0,0,1,0,0);g.fillStyle=OFF?(dk?'#1b1f26':'#3b4351'):(dk?'#1e3a28':'#5e9f58');g.fillRect(0,0,cv.width,cv.height);\n g.setTransform(dpr*cam.z,0,0,dpr*cam.z,dpr*(vw/2-cam.x*cam.z),dpr*(vh/2-cam.y*cam.z));\n if(OFF){g.fillStyle=dk?'#2a2f38':'#e9e5dc';g.beginPath();g.roundRect(46,46,1108,748,10);g.fill();g.strokeStyle=dk?'#5c6675':'#6f7a87';g.lineWidth=8;g.stroke()}else{g.fillStyle=dk?'#2f5a3a':'#8dcc7c';g.beginPath();g.roundRect(30,14,1140,792,16);g.fill()}\n if(officeMapImage&&officeMapImage.complete&&officeMapImage.naturalWidth){g.save();g.globalAlpha=.92;g.drawImage(officeMapImage,30,14,1140,792);g.restore()}\n const SW=dk?'#5b564c':'#e4d8c2',AS=dk?'#2b2d33':'#4d4e57';\n const hasMap=!!(officeMapImage&&officeMapImage.complete&&officeMapImage.naturalWidth);\n if(!hasMap&&OFF){for(const w of O.roads){g.fillStyle=dk?'#39404b':'#cfd7de';g.fillRect(w.x,w.y,w.w,w.h);g.strokeStyle=dk?'#4a5361':'#b8c3cc';g.lineWidth=1;g.strokeRect(w.x+.5,w.y+.5,w.w-1,w.h-1)}g.fillStyle=dk?'#465061':'#bcc7d0';const L=O.roads[1]||{x:575,y:60,w:50,h:720};g.fillRect(L.x-15,782,L.w+30,10);g.fillStyle=dk?'#cfd8e3':'#2a3a4a';g.font='bold 11px system-ui';g.textAlign='center';g.fillText('LOBBY · ENTRANCE',L.x+L.w/2,776);g.textAlign='left'}\n if(!hasMap&&!OFF){g.fillStyle=SW;for(const w of O.roads)g.fillRect(w.x-8,w.y-8,w.w+16,w.h+16);g.beginPath();g.arc(600,410,108,0,7);g.fill();\n g.fillStyle=AS;for(const w of O.roads)g.fillRect(w.x,w.y,w.w,w.h);\n g.strokeStyle='#e8e8e8';g.lineWidth=2;g.setLineDash([14,12]);for(const w of O.roads){g.beginPath();if(w.w>w.h){g.moveTo(w.x,w.y+w.h/2);g.lineTo(w.x+w.w,w.y+w.h/2)}else{g.moveTo(w.x+w.w/2,w.y);g.lineTo(w.x+w.w/2,w.y+w.h)}g.stroke()}g.setLineDash([]);\n g.fillStyle=AS;g.beginPath();g.arc(600,410,100,0,7);g.fill();g.fillStyle=SW;g.beginPath();g.arc(600,410,66,0,7);g.fill();g.fillStyle=dk?'#6a604f':'#d8c8a8';g.beginPath();g.arc(600,410,60,0,7);g.fill();\n g.fillStyle='#eee';for(const c of O.cross)for(let t=0;t<(c.w>c.h?c.h:c.w);t+=6)c.w>c.h?g.fillRect(c.x,c.y+t,c.w,3):g.fillRect(c.x+t,c.y,3,c.h);\n g.fillStyle='#bfc9d1';g.beginPath();g.arc(S.fountain.x,S.fountain.y,S.fountain.r+5,0,7);g.fill();g.fillStyle='#6bb8d8';g.beginPath();g.arc(S.fountain.x,S.fountain.y,S.fountain.r,0,7);g.fill();g.fillStyle='#a8dcef';g.beginPath();g.arc(S.fountain.x,S.fountain.y,9,0,7);g.fill();}\n if(editMode&&!hasMap){g.fillStyle=dk?'#6b5f48':'#dcc9a2';for(const i of ED.pa)g.fillRect((i%GW)*CS,(i/GW|0)*CS,CS,CS);}\n const rs=[...O.rooms].sort((a,b)=>a.y-b.y);\n for(const r of rs){if(editMode&&!r.open){g.fillStyle='rgba(125,170,120,.10)';g.strokeStyle=dk?'rgba(45,90,53,.85)':'rgba(79,154,92,.85)';g.lineWidth=5;g.beginPath();g.roundRect(r.x-12,r.y-14,r.w+24,r.h+26,10);g.fill();g.stroke();}\n  if(r.open){if(!hasMap){g.fillStyle=dk?'#4f4a3d':'#e4d8c2';g.beginPath();g.roundRect(r.x+10,r.y+10,r.w-20,r.h-20,30);g.fill();g.fillStyle=dk?'#3d7344':'#a4d68c';g.beginPath();g.roundRect(r.x+24,r.y+24,r.w-48,r.h-48,24);g.fill();g.fillStyle='#6bb8d8';g.beginPath();g.ellipse(S.pond.x,S.pond.y,S.pond.rx,S.pond.ry,0,0,7);g.fill()}if(!hasMap||editMode){g.fillStyle=dk?'#e4edf6':'#2a3a4a';g.font='bold 12px system-ui';g.fillText(r.label,r.x+10,r.y+4)}continue}\n  if(editMode||(OFF&&!hasMap)){const fl=k(FLO[r.id]||r.color||'#ddd'),H=34,ed=dk?'#52677c':'#b9a98e';\n  g.fillStyle=OFF&&!hasMap?fl:'rgba(245,240,225,.13)';g.fillRect(r.x,r.y,r.w,r.h);if(OFF&&!hasMap){g.strokeStyle='rgba(0,0,0,.05)';g.lineWidth=1;for(let yy=r.y+20;yy<r.y+r.h;yy+=20){g.beginPath();g.moveTo(r.x,yy);g.lineTo(r.x+r.w,yy);g.stroke()}}g.strokeStyle=ed;g.lineWidth=2;g.strokeRect(r.x,r.y,r.w,r.h);\n  const gp=(f)=>r.doors.filter(f).map(d=>d),sg=(a0,a1,gs)=>{let s=[[a0,a1]];for(const c of gs)s=s.flatMap(([a,b])=>c+20<=a||c-20>=b?[[a,b]]:[[a,c-20],[c+20,b]].filter(q=>q[1]-q[0]>2));return s},\n   T=gp(d=>Math.abs(d[1]-r.y)<3).map(d=>d[0]),B=gp(d=>Math.abs(d[1]-r.y-r.h)<3).map(d=>d[0]),Lf=gp(d=>Math.abs(d[0]-r.x)<3).map(d=>d[1]),Rt=gp(d=>Math.abs(d[0]-r.x-r.w)<3).map(d=>d[1]);\n  for(const[a,b]of sg(r.x,r.x+r.w,T)){poly([P2(a,r.y,0),P2(b,r.y,0),P2(b,r.y,H),P2(a,r.y,H)],k('#f4efe6'),ed);if(b-a>90)for(const f of[.25,.6,.85]){const wx=a+(b-a)*f;poly([P2(wx-14,r.y,12),P2(wx+14,r.y,12),P2(wx+14,r.y,26),P2(wx-14,r.y,26)],dk?'#2f4a63':'#bfe3f5','#8aa')}}\n  for(const[a,b]of sg(r.x,r.x+r.w,B))poly([P2(a,r.y+r.h,0),P2(b,r.y+r.h,0),P2(b,r.y+r.h,9),P2(a,r.y+r.h,9)],k('#e1d8c8'),ed);\n  for(const[a,b]of sg(r.y,r.y+r.h,Lf))poly([P2(r.x-3,a,0),P2(r.x+1,a,0),P2(r.x+1,b,0),P2(r.x-3,b,0)],k('#e1d8c8'));\n  for(const[a,b]of sg(r.y,r.y+r.h,Rt))poly([P2(r.x+r.w-1,a,0),P2(r.x+r.w+3,a,0),P2(r.x+r.w+3,b,0),P2(r.x+r.w-1,b,0)],k('#e1d8c8'));\n  g.fillStyle=k('#b98f5a');for(const d of r.doors)Math.abs(d[0]-r.x)<3||Math.abs(d[0]-r.x-r.w)<3?g.fillRect(d[0]-3,d[1]-14,6,28):g.fillRect(d[0]-14,d[1]-3,28,6);\n  }if(!hasMap||editMode){g.fillStyle=dk?'#e4edf6':'#2a3a4a';g.font='bold 11px system-ui';g.fillText(r.label,r.x+8,r.y-8)}}\n if(document.getElementById('mesh').checked||editMode){g.fillStyle='rgba(31,143,138,.28)';for(let i=0;i<GW*GH;i++)if(wk[i])g.fillRect((i%GW)*CS+1,(i/GW|0)*CS+1,CS-2,CS-2);\n  g.strokeStyle='#e0556b';g.lineWidth=2;for(const a of Object.values(A))if(a.pts.length){g.beginPath();g.moveTo(a.x,a.y);a.pts.forEach(p=>g.lineTo(p.x,p.y));g.stroke()}}\n const items=[];\n if(!hasMap)for(const d of O.decor)items.push([d.y,()=>tree(d.x,d.y,dk,d.k)]);\n if(!hasMap)for(const r of O.rooms)if(!r.open)items.push([r.y+r.h-8,()=>plant(r.x+r.w-16,r.y+r.h-8,dk)],[r.y+30,()=>plant(r.x+14,r.y+26,dk)]);\n for(const f of O.furniture)if(f.placed?editMode:!hasMap)items.push([f.y+f.h,()=>{if(f.placed){g.save();g.globalAlpha=.85;const sc=Math.min(f.w/(f.k==='table'?44:f.k==='toilet'?28:24),f.h/(f.k==='table'?30:f.k==='toilet'?34:24));g.translate(f.x+f.w/2,f.y+f.h/2);g.scale(sc,sc);g.translate(-(f.x+f.w/2),-(f.y+f.h/2))}if(f.k==='chair'){g.save();g.translate(f.x+f.w/2,f.y+f.h/2);g.fillStyle='#8b6548';g.strokeStyle='#49372b';g.lineWidth=2;g.beginPath();g.roundRect(-9,-10,18,13,4);g.fill();g.stroke();g.fillRect(-8,2,3,9);g.fillRect(5,2,3,9);g.fillStyle='#c69a6d';g.fillRect(-8,-12,16,4);g.restore()}else if(f.k==='toilet'){g.save();g.translate(f.x+f.w/2,f.y+f.h/2);g.fillStyle='#f3f5f6';g.strokeStyle='#65727c';g.lineWidth=2;g.fillRect(-11,-16,22,9);g.strokeRect(-11,-16,22,9);g.beginPath();g.ellipse(0,5,11,13,0,0,Math.PI*2);g.fill();g.stroke();g.fillStyle='#b9dce8';g.beginPath();g.ellipse(0,5,6,8,0,0,Math.PI*2);g.fill();g.restore()}else if(f.placed&&f.k==='table'){g.fillStyle='#b98f5a';g.strokeStyle='#6f5232';g.lineWidth=2;g.beginPath();g.roundRect(f.x+f.w/2-22,f.y+f.h/2-15,44,30,4);g.fill();g.stroke()}else box(f.x,f.y,f.w,f.h,FH[f.k]||10,k(FC[f.k]||'#b98f5a'));if(f.placed){g.restore();g.save();g.strokeStyle=ED.selF===f?'#1f8f8a':'rgba(255,181,71,.95)';g.lineWidth=ED.selF===f?3:2;g.setLineDash([5,4]);g.strokeRect(f.x,f.y,f.w,f.h);g.setLineDash([]);g.font='bold 9px system-ui';g.fillStyle='#1b2430';g.textAlign='center';g.fillText(f.k==='chair'?'SIT':f.k==='table'?'WORK':'WC',f.x+f.w/2,f.y-4);if(ED.selF===f){g.fillStyle='#1f8f8a';g.fillRect(f.x+f.w-6,f.y+f.h-6,12,12)}g.restore()}}]);\n if(!hasMap)for(const n of Object.values(O.desks)){const p=O.nodes[n];items.push([p.y+22,()=>{box(p.x-24,p.y+8,48,18,11,k('#b98f5a'));box(p.x-8,p.y+11,16,2,19,k('#44505e'))}])}\n if(!hasMap&&!OFF)items.push([S.bridge.y+S.bridge.h,()=>box(S.bridge.x,S.bridge.y,S.bridge.w,S.bridge.h,5,k('#8a5a3a'))],[S.gazebo.y+S.gazebo.r,()=>{box(S.gazebo.x-24,S.gazebo.y-22,48,44,16,k('#5a4a3c'));g.fillStyle=k('#8a6a4e');g.beginPath();g.arc(S.gazebo.x,S.gazebo.y-26,27,0,7);g.fill()}]);\n for(const a of Object.values(A)){a.sx=a.x;a.sy=a.y;items.push([a.y+6,()=>drawAgentAt(a,a.x,a.y,now)])}\n items.sort((a,b)=>a[0]-b[0]).forEach(t=>t[1]());\n g.font='bold 9px system-ui';g.textAlign='center';g.lineJoin='round';for(const a of Object.values(A)){g.lineWidth=3;g.strokeStyle=dk?'rgba(0,0,0,.75)':'rgba(255,255,255,.9)';g.strokeText(a.name,a.x,a.y+12);g.fillStyle=dk?'#fff':'#123';g.fillText(a.name,a.x,a.y+12)}g.textAlign='left';\n if(editMode){if((O.waypoints||[]).length){g.save();g.strokeStyle='#ffb547';g.fillStyle='#ffb547';g.lineWidth=3;g.setLineDash([7,6]);g.beginPath();O.waypoints.forEach((p,i)=>i?g.lineTo(p.x,p.y):g.moveTo(p.x,p.y));g.stroke();g.setLineDash([]);O.waypoints.forEach((p,i)=>{g.beginPath();g.arc(p.x,p.y,7,0,7);g.fill();g.fillStyle='#1b2430';g.font='bold 9px system-ui';g.textAlign='center';g.fillText(String(i+1),p.x,p.y+3);g.fillStyle='#ffb547'});g.restore()}for(const r of O.rooms){if(r.open)continue;g.fillStyle='#e0556b';for(const d of r.doors){g.beginPath();g.arc(d[0],d[1],6,0,7);g.fill()}if(ED.sel===r){g.strokeStyle='#1f8f8a';g.lineWidth=3;g.setLineDash([8,5]);g.strokeRect(r.x,r.y,r.w,r.h);g.setLineDash([]);g.fillStyle='#1f8f8a';for(const[cx,cy]of[[r.x,r.y],[r.x+r.w,r.y],[r.x,r.y+r.h],[r.x+r.w,r.y+r.h]])g.fillRect(cx-6,cy-6,12,12);g.fillStyle='#fff';g.strokeStyle='#1f8f8a';g.lineWidth=2;for(const[cx,cy]of[[r.x+r.w/2,r.y],[r.x+r.w/2,r.y+r.h],[r.x,r.y+r.h/2],[r.x+r.w,r.y+r.h/2]]){g.fillRect(cx-5,cy-5,10,10);g.strokeRect(cx-5,cy-5,10,10)}}}}\n for(const a of Object.values(A)){if(a.bub&&now<a.bub.until){g.font=(a.bub.real?'bold ':'')+'11px system-ui';const L=wrap(a.bub.text,22),w=Math.max(...L.map(l=>g.measureText(l).width))+14,hh=L.length*13+9,bx=Math.min(1190-w,Math.max(10,a.sx-w/2)),by=Math.max(4,a.sy-(a.sprite?54:48)-hh-6);\n  g.fillStyle=dk?'#101a23':'#fff';g.strokeStyle=a.bub.real?'#1f8f8a':'#9aa7b5';g.lineWidth=a.bub.real?2.2:1.1;g.beginPath();g.roundRect(bx,by,w,hh,7);g.fill();g.stroke();\n  g.fillStyle=dk?'#e6eef6':'#1a2430';L.forEach((l,i)=>g.fillText(l,bx+7,by+15+i*13))}}}\nlet vw=0,vh=0,dpr=1;const cam={auto:false,x:600,y:340,z:.7,tx:null,ty:null,tz:null};\nfunction fit(){const r=cv.parentElement.getBoundingClientRect();if(!r.width)return;dpr=Math.min(devicePixelRatio||1,2.5);vw=r.width;vh=r.height;cv.width=Math.round(vw*dpr);cv.height=Math.round(vh*dpr);cv.style.width=vw+'px';cv.style.height=vh+'px';const l=isLand();if(l!==fit.l){fit.l=l;if(l)ov(true);else{cam.auto=false;flyTo(600,410,Math.max(minZ(),vw*.94/560),true)}}else if(l&&cam.auto)ov(true);clampCam()}\nconst minZ=()=>Math.min(vw/1200,vh/815)*.9,isLand=()=>vw>vh;\nfunction ov(now){cam.auto=true;flyTo(600,405,Math.min(vw/1200,vh/815),now)}\n// Keep the office on screen: the view may run past the map edge by at most ~35% of half the screen.\nfunction clampCam(){cam.z=Math.min(2.4,Math.max(minZ(),cam.z));const ax=(c,half,size)=>{const m=half*.35,lo=half-m,hi=size-half+m;return Math.min(Math.max(lo,hi),Math.max(Math.min(lo,hi),c))};if(!vw||!vh)return;cam.x=ax(cam.x,vw/2/cam.z,1200);cam.y=ax(cam.y,vh/2/cam.z,815)}\nfunction flyTo(x,y,z,now){if(now){cam.x=x;cam.y=y;cam.z=z;clampCam()}else{cam.tx=x;cam.ty=y;cam.tz=Math.min(2.4,Math.max(minZ(),z))}}\nfunction focusRoom(r,now){flyTo(r.x+r.w/2,r.y+r.h/2-10,Math.min(2,vw*.94/(r.w+70)),now)}\nfunction focusAgent(a){if(!A[a.id])return;if(isLand()&&cam.auto){flyTo(600+170/cam.z,405,cam.z);return}const z=Math.max(cam.z,1.4);flyTo(a.sx,a.sy-20+vh*.2/z,z)}\nnew ResizeObserver(fit).observe(cv.parentElement);fit();\n{const bar=document.getElementById('chips'),first=bar.firstChild,mk=(t,f)=>{const b=document.createElement('button');b.textContent=t;b.onclick=f;bar.insertBefore(b,first)};\n mk('Overview',()=>ov(false));for(const r of O.rooms)mk(r.label,()=>{cam.auto=false;focusRoom(r)})}\n// Overview shortcut removed; main screen is intentionally settings-only.\nconst ptrs=new Map();let tap=null;\ncv.addEventListener('pointerdown',e=>{cv.setPointerCapture(e.pointerId);ptrs.set(e.pointerId,{x:e.offsetX,y:e.offsetY});cam.tx=null;tap=ptrs.size===1?{t:performance.now(),m:0}:null;if(editMode)ptrs.size===1?edDown(...W(e.offsetX,e.offsetY)):ED.drag=null});\nfunction zoomAt(px,py,f){const z0=cam.z,z1=Math.min(2.4,Math.max(minZ(),z0*f)),ix=cam.x+(px-vw/2)/z0,iy=cam.y+(py-vh/2)/z0;cam.z=z1;cam.x=ix-(px-vw/2)/z1;cam.y=iy-(py-vh/2)/z1;clampCam()}\ncv.addEventListener('pointermove',e=>{const p=ptrs.get(e.pointerId);if(!p)return;const nx=e.offsetX,ny=e.offsetY,dx=nx-p.x,dy=ny-p.y;\n if(ED.drag&&ptrs.size===1){edMove(...W(nx,ny));p.x=nx;p.y=ny;return}\n if(ptrs.size===1){if(tap){tap.m+=Math.hypot(dx,dy);if(tap.m>8){cam.auto=false;if(!editMode||ED.tool==='pan'){cam.tx=null;cam.x-=dx/cam.z;cam.y-=dy/cam.z;clampCam()}}}}\n else if(ptrs.size===2){tap=null;const o=[...ptrs.entries()].find(([id])=>id!==e.pointerId)[1],d0=Math.hypot(p.x-o.x,p.y-o.y),d1=Math.hypot(nx-o.x,ny-o.y);if(d0>0)zoomAt((nx+o.x)/2,(ny+o.y)/2,d1/d0)}\n p.x=nx;p.y=ny});\nconst W=(px,py)=>[cam.x+(px-vw/2)/cam.z,cam.y+(py-vh/2)/cam.z];\nconst endP=e=>{if(ED.drag){edUp();ED.drag=null}else if(tap&&tap.m<8&&performance.now()-tap.t<500){editMode?edTap(...W(e.offsetX,e.offsetY)):doTap(e.offsetX,e.offsetY)}tap=null;ptrs.delete(e.pointerId)};\ncv.addEventListener('pointerup',endP);cv.addEventListener('pointercancel',e=>{ED.drag=null;tap=null;ptrs.delete(e.pointerId)});\ncv.addEventListener('wheel',e=>{e.preventDefault();cam.tx=null;cam.auto=false;zoomAt(e.offsetX,e.offsetY,Math.exp(-e.deltaY*.0012))},{passive:false});\ndocument.getElementById('zoomIn').addEventListener('click',()=>{if(office3d)return office3d.zoom(1.25);cam.tx=null;cam.auto=false;zoomAt(vw/2,vh/2,1.2)});document.getElementById('zoomOut').addEventListener('click',()=>{if(office3d)return office3d.zoom(1/1.25);cam.tx=null;cam.auto=false;zoomAt(vw/2,vh/2,1/1.2)});document.getElementById('viewReset').addEventListener('click',()=>office3d?office3d.reset():ov(true));\n// ---- 3D view (office3d.js, loaded on demand) ----\nlet office3d=null;\nasync function setView3D(on){const b=document.getElementById('view3d');if(!b)return;\n if(!on){if(office3d){office3d.destroy();office3d=null}cv.style.visibility='';b.textContent='3D';b.classList.remove('on');b.title='Switch to 3D view';localStorage.setItem('offic8-view','2d');return}\n if(office3d||editMode)return;b.disabled=true;b.textContent='…';\n try{const m=await import('/office3d.js');const box=document.createElement('div');box.id='office3d';cv.after(box);\n  office3d=m.mount(box,{layout:()=>O,agents:()=>Object.values(A),drawAgentInto,wrap,openAgent:a=>open(a),closeSide,isDark:()=>matchMedia('(prefers-color-scheme:dark)').matches});\n  cv.style.visibility='hidden';b.textContent='2D';b.classList.add('on');b.title='Back to the 2D map';localStorage.setItem('offic8-view','3d')}\n catch(e){alert('The 3D view could not start on this device: '+e.message);b.textContent='3D'}finally{b.disabled=false}}\ndocument.getElementById('view3d').addEventListener('click',()=>setView3D(!office3d));\nfunction doTap(px,py){const ix=cam.x+(px-vw/2)/cam.z,iy=cam.y+(py-vh/2)/cam.z,tol=Math.max(18,22/cam.z);\n const hit=Object.values(A).filter(a=>Math.abs(ix-a.sx)<tol&&iy>a.sy-64&&iy<a.sy+tol*.6).sort((a,b)=>Math.abs(ix-a.sx)-Math.abs(ix-b.sx))[0];\n if(hit)open(hit);else closeSide()}\nfunction closeSide(){if(wcPhone())ccPhoneOpen=false;renderCommandCenter();if(isLand()&&cam.auto)flyTo(600,405,cam.z)}\nlet last=performance.now();(function f(now){const dt=Math.min(.1,(now-last)/1000);step(dt);last=now;if(cam.tx!=null){const k=Math.min(1,dt*6);cam.x+=(cam.tx-cam.x)*k;cam.y+=(cam.ty-cam.y)*k;cam.z+=(cam.tz-cam.z)*k;if(Math.abs(cam.tx-cam.x)<.5&&Math.abs(cam.tz-cam.z)<.003)cam.tx=null}if(vw&&!office3d)draw(now);requestAnimationFrame(f)})(last);\n// click -> side panel\nlet cur=null;const side=document.getElementById('side');\nlet ccPhoneOpen=false;\nfunction ccPillSync(){const pill=document.getElementById('ccPill');if(pill)pill.hidden=!(wcPhone()&&side.classList.contains('command-center')&&!side.classList.contains('open'))}\nfunction ccSync(){if(side.classList.contains('command-center')){const show=!wcPhone()||ccPhoneOpen;if(side.classList.contains('open')!==show)side.classList.toggle('open',show)}ccPillSync()}\nnew MutationObserver(ccPillSync).observe(side,{attributes:true,attributeFilter:['class']});document.getElementById('ccPill').onclick=()=>{ccPhoneOpen=true;ccSync()};\nfunction renderCommandCenter(){\n side.classList.remove('agent-panel');side.classList.add('open','command-center');setTimeout(ccSync,0);\n const active=Object.values(A).filter(a=>a.status==='working'||a.status==='wander'||a.status==='talking'||a.status==='drinking-coffee').length;\n const tasks=Object.values(A).filter(a=>a.status==='working').length;\n side.innerHTML='<div style=\"display:flex;align-items:center;justify-content:space-between;gap:8px\"><div><div class=\"cc-muted\">OFFIC8</div><h3>Command Center</h3></div><span class=\"badge\">● Office view</span><button type=\"button\" id=\"ccClose\" class=\"cc-close\" aria-label=\"Hide Command Center\">✕</button></div><div class=\"cc-muted\">Your AI office at a glance</div><div class=\"cc-statgrid\"><div class=\"cc-stat\"><strong>'+R.filter(r=>!r.inactive).length+'</strong><span class=\"cc-muted\">Registered agents</span></div><div class=\"cc-stat\"><strong>'+tasks+'</strong><span class=\"cc-muted\">Working now</span></div><div class=\"cc-stat\"><strong>'+active+'</strong><span class=\"cc-muted\">Active / moving</span></div><div class=\"cc-stat\"><strong>'+wcThreads.length+'</strong><span class=\"cc-muted\">Conversation threads</span></div></div><div class=\"cc-section\"><b>AGENT STATUS</b><div id=\"ccAgents\"></div></div><div class=\"cc-section\"><b>QUICK ACCESS</b><button class=\"cc-action\" id=\"ccApi\">⚙ API Management & integrations</button><button class=\"cc-action\" id=\"ccSprites\">🧍 Character animations</button></div>';\n const list=side.querySelector('#ccAgents');\n for(const r of R.filter(x=>!x.inactive)){const a=A[r.id]||r,el=document.createElement('div');el.className='cc-agent';const left=document.createElement('span');left.innerHTML='<span class=\"cc-dot\"></span>';left.append(document.createTextNode(r.name));const status=document.createElement('span');status.className='cc-muted';status.textContent=String(a.status||'idle').replace(/-/g,' ');el.append(left,status);el.onclick=()=>open(a);list.append(el)}\n side.querySelector('#ccApi').onclick=()=>{showSettings();setSettingsTab('api')};\n side.querySelector('#ccClose').onclick=()=>{ccPhoneOpen=false;ccSync()};\n side.querySelector('#ccSprites').onclick=()=>{showSettings();setSettingsTab('assets')};\n}\nside.onclick=e=>{if(e.target.id==='x'){OfficeVoice.hangup();if(cur&&side.classList.contains('agent-panel'))OfficeAudio.play(cur.id,'goodbye');closeSide()}};\nlet agentPanelMode='chat';\nfunction open(a,threadId){\n cur=a;OfficeAudio.play(a.id,'greet');setTimeout(()=>OfficeVoice.wire(),0);focusAgent(a);if(A[a.id]){A[a.id].animationOverride='wave';A[a.id].animationUntil=Date.now()+2600}side.classList.remove('command-center');side.classList.add('open');\n const thread=threadId?wcThreads.find(t=>t.id===threadId):wcEnsureDirect(a.id);if(thread)wcActive=thread.id;\n const bio=agentBios[a.id]||{},profile=bio.bio||bio.description||bio.traits||a.mission||a.title||'AI office specialist';\n side.classList.add('agent-panel');if(wcShortLand())wcSetCollapsed(true,false);\n side.innerHTML='<header class=\"ap-head\" id=\"agentBanner\"><div class=\"ap-row\"><img class=\"ap-avatar\" id=\"agentAvatar\" alt=\"\"><div class=\"ap-id\"><h3 id=\"agentName\"></h3><div class=\"ap-sub\"><span class=\"ap-dot\"></span><span id=\"agentChatTitle\"></span></div></div><button type=\"button\" class=\"ap-icon\" id=\"agentClearChat\" title=\"Clear this conversation\" aria-label=\"Clear this conversation\">🗑</button><button id=\"x\" class=\"ap-icon\" aria-label=\"Close panel\" title=\"Close\">✕</button></div><details class=\"ap-about\"><summary>About this agent</summary><p id=\"agentBio\"></p></details><div class=\"ap-tabs\" role=\"tablist\" aria-label=\"Agent panel\"><button type=\"button\" role=\"tab\" data-mode=\"chat\" class=\"active\">Chat</button><button type=\"button\" role=\"tab\" data-mode=\"tasks\">Tasks<span class=\"ap-count\" id=\"apTaskCount\"></span></button><button type=\"button\" role=\"tab\" data-mode=\"files\">Files<span class=\"ap-count\" id=\"apFileCount\"></span></button></div></header>'\n +'<section id=\"agentChat\" class=\"ap-pane\" data-pane=\"chat\"><div id=\"agentTranscript\" aria-live=\"polite\"></div><button type=\"button\" class=\"ap-jump\" id=\"apJump\" hidden>↓ New messages</button><div id=\"agentComposer\"><button type=\"button\" id=\"agentVoiceToggle\" class=\"ap-voicebtn\" title=\"Voice replies off — tap so the agent answers out loud\" aria-label=\"Voice replies\">🔇</button><textarea id=\"agentMessage\" rows=\"1\" maxlength=\"4000\"></textarea><button type=\"button\" id=\"agentMic\" class=\"ap-voicebtn\" title=\"Tap to talk, tap again to send\" aria-label=\"Talk\">🎤</button><button type=\"button\" id=\"agentCall\" class=\"ap-voicebtn\" title=\"Call mode: talk hands-free\" aria-label=\"Call\">📞</button><button id=\"agentSend\" title=\"Send\" aria-label=\"Send\" disabled>➤</button></div><div class=\"ap-hintline\" id=\"apHint\">Enter to send · 🎤 talk · 📞 call (hands-free) · 🔇/🔊 voice replies</div></section>'\n +'<section class=\"ap-pane\" data-pane=\"tasks\" hidden><div class=\"ap-scroll\"><button type=\"button\" class=\"ap-newtask\" id=\"apNewTaskBtn\">＋ Assign a new task</button><form id=\"apTaskForm\" class=\"ap-taskform\" hidden><label>Task title<input name=\"title\" maxlength=\"180\" required placeholder=\"e.g. Summarise Q1 sales figures\"></label><label>Instructions<textarea name=\"instructions\" rows=\"5\" maxlength=\"12000\" required placeholder=\"What should be done, and what should the result look like?\"></textarea></label><div class=\"ap-reffiles\"><div class=\"ap-reffiles-head\"><b>Reference files</b><label class=\"ap-btn ap-upload-inline\">＋ Upload<input type=\"file\" id=\"apTaskUpload\" multiple hidden></label></div><div id=\"apRefList\"></div><small>Up to 5. Text files (TXT, MD, CSV, JSON, HTML, code) are read by the agent; for other files only the name is passed on.</small></div><div class=\"ap-formrow\"><button type=\"button\" class=\"ap-btn\" id=\"apTaskCancel\">Cancel</button><button type=\"submit\" class=\"ap-primary\" id=\"apTaskSubmit\">Assign task</button></div><div class=\"ap-formstatus\" id=\"apTaskStatus\"></div></form><div class=\"ap-bar\"><span id=\"agentTasksStatus\"></span><button type=\"button\" class=\"ap-btn\" id=\"agentTasksRefresh\">↻ Refresh</button></div><div id=\"agentTaskList\"></div></div></section>'\n +'<section class=\"ap-pane\" data-pane=\"files\" hidden><div class=\"ap-scroll\"><label class=\"agent-upload\" id=\"apDrop\">＋ Upload reference / file<small>Click or drop files here · up to 20 MB each</small><input id=\"agentFileInput\" type=\"file\" multiple hidden></label><div class=\"ap-bar\"><b>Work files</b><span id=\"agentFilesStatus\"></span></div><div id=\"agentFileList\"></div><button type=\"button\" id=\"agentClearFiles\" class=\"ap-btn danger agent-clear-files\">Clear all files</button></div></section>';\n document.getElementById('agentName').textContent=a.name;\n document.getElementById('agentBio').textContent=profile;\n const av=document.getElementById('agentAvatar'),banner=document.getElementById('agentBanner');av.style.visibility='visible';av.src=bio.profileUrl||('/api/agent-media/'+a.id+'/profile');av.onerror=()=>{av.style.visibility='hidden'};banner.style.backgroundImage='linear-gradient(180deg,rgba(9,24,19,.55),rgba(9,24,19,.92)),url(\"'+(bio.bannerUrl||('/api/agent-media/'+a.id+'/banner'))+'\")';\n side.querySelectorAll('[data-mode]').forEach(btn=>btn.onclick=()=>setAgentPanelMode(btn.dataset.mode,a));\n const msg=document.getElementById('agentMessage'),send=document.getElementById('agentSend'),tr=document.getElementById('agentTranscript'),jump=document.getElementById('apJump');\n const grow=()=>{msg.style.height='auto';msg.style.height=Math.min(msg.scrollHeight,140)+'px';send.disabled=!msg.value.trim()||msg.disabled||wcPending};\n msg.addEventListener('input',grow);\n msg.addEventListener('keydown',e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();wcSendActive()}});\n send.onclick=wcSendActive;\n tr.addEventListener('scroll',()=>{if(tr.scrollHeight-tr.scrollTop-tr.clientHeight<40)jump.hidden=true});\n jump.onclick=()=>{tr.scrollTop=tr.scrollHeight;jump.hidden=true};\n document.getElementById('agentClearChat').onclick=()=>{\n   const active=wcThreads.find(t=>t.id===wcActive);\n   if(!active||!active.messages.length)return;\n   if(!confirm('Clear only this conversation with '+(wcName(active))+'?'))return;\n   if(active.kind!=='direct')return;\n   fetch('/api/chat/'+encodeURIComponent(wcTarget(active))+'/history',{method:'DELETE'}).then(r=>{if(!r.ok)throw Error();active.messages=[];active.last=null;active.loadedAt=Date.now();wcPaint(active.id);wcLoadConversations()}).catch(()=>alert('Could not clear this conversation.'));\n };\n const uploadFiles=async files=>{if(!files.length)return;const status=document.getElementById('agentFilesStatus');for(const file of files){if(file.size>20*1024*1024){status.textContent=file.name+' exceeds 20 MB.';continue}status.textContent='Uploading '+file.name+'…';try{const r=await fetch('/api/work-files/'+encodeURIComponent(a.id),{method:'POST',headers:{'Content-Type':file.type||'application/octet-stream','X-File-Name':encodeURIComponent(file.name)},body:file});const d=await r.json();if(!r.ok)throw new Error(d.error||'Upload failed');}catch(err){status.textContent=err.message;return}}loadAgentWorkFiles(a.id)};\n document.getElementById('agentFileInput').onchange=async e=>{const files=[...e.target.files];e.target.value='';await uploadFiles(files)};\n const drop=document.getElementById('apDrop');\n drop.addEventListener('dragover',e=>{e.preventDefault();drop.classList.add('drag')});\n drop.addEventListener('dragleave',()=>drop.classList.remove('drag'));\n drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('drag');uploadFiles([...(e.dataTransfer?.files||[])])});\n document.getElementById('agentClearFiles').onclick=async()=>{if(!confirm('Delete all work files for '+a.name+'?'))return;try{const r=await fetch('/api/work-files/'+encodeURIComponent(a.id),{method:'DELETE'});const d=await r.json();if(!r.ok)throw new Error(d.error||'Could not clear files');loadAgentWorkFiles(a.id)}catch(err){document.getElementById('agentFilesStatus').textContent=err.message}};\n document.getElementById('agentTasksRefresh').onclick=()=>loadAgentTasks(a.id);\n const taskForm=document.getElementById('apTaskForm'),taskBtn=document.getElementById('apNewTaskBtn'),refList=document.getElementById('apRefList'),taskStatus=document.getElementById('apTaskStatus');\n const picked=new Set();\n const renderRefs=async()=>{refList.textContent='Loading files…';try{const r=await fetch('/api/work-files/'+encodeURIComponent(a.id));const d=await r.json();if(!r.ok)throw new Error(d.error||'Could not load files');refList.innerHTML='';if(!d.length){refList.textContent='No files yet — upload one above.';return}for(const f of d){const l=document.createElement('label');l.className='ap-refitem';const c=document.createElement('input');c.type='checkbox';c.checked=picked.has(f.id);c.onchange=()=>{if(c.checked){if(picked.size>=5){c.checked=false;taskStatus.textContent='You can attach up to 5 files.';return}picked.add(f.id)}else picked.delete(f.id)};const sp=document.createElement('span');sp.textContent=f.name+' · '+formatFileSize(f.size);l.append(c,sp);refList.append(l)}}catch(err){refList.textContent=err.message}};\n const openForm=on=>{taskForm.hidden=!on;taskBtn.hidden=on;taskStatus.textContent='';if(on){renderRefs();taskForm.elements.title.focus()}};\n taskBtn.onclick=()=>openForm(true);\n document.getElementById('apTaskCancel').onclick=()=>{taskForm.reset();picked.clear();openForm(false)};\n document.getElementById('apTaskUpload').onchange=async e=>{const files=[...e.target.files];e.target.value='';for(const file of files){if(file.size>20*1024*1024){taskStatus.textContent=file.name+' exceeds 20 MB.';continue}taskStatus.textContent='Uploading '+file.name+'…';try{const r=await fetch('/api/work-files/'+encodeURIComponent(a.id),{method:'POST',headers:{'Content-Type':file.type||'application/octet-stream','X-File-Name':encodeURIComponent(file.name)},body:file});const d=await r.json();if(!r.ok)throw new Error(d.error||'Upload failed');if(picked.size<5)picked.add(d.id)}catch(err){taskStatus.textContent=err.message;return}}taskStatus.textContent='';renderRefs();loadAgentWorkFiles(a.id)};\n taskForm.onsubmit=async e=>{e.preventDefault();const title=taskForm.elements.title.value.trim(),instructions=taskForm.elements.instructions.value.trim();if(!title||!instructions)return;const submit=document.getElementById('apTaskSubmit');submit.disabled=true;submit.textContent='Working…';taskStatus.textContent=a.name+' is working on it. This can take a minute…';\n  const list=document.getElementById('agentTaskList'),ph=document.createElement('div');ph.className='agent-task-card';ph.innerHTML='<div class=\"agent-task-head\"><strong></strong><span class=\"agent-task-status\">in progress</span></div><small class=\"agent-task-meta\">From you · just now</small>';ph.querySelector('strong').textContent=title;list.prepend(ph);\n  try{const r=await fetch('/api/inbox',{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({agent:a.id,title,instructions,file_ids:[...picked]})});const d=await r.json();if(!r.ok&&!d.task_id)throw new Error(d.error||'Could not assign the task');taskForm.reset();picked.clear();openForm(false);if(!d.ok)alert('Task was created but failed: '+(d.error||'unknown error'))}catch(err){ph.remove();taskStatus.textContent=err.message}finally{submit.disabled=false;submit.textContent='Assign task';loadAgentTasks(a.id)}};\n if(thread)wcOpen(thread.id);\n setAgentPanelMode('chat',a);\n loadAgentTasks(a.id);loadAgentWorkFiles(a.id);\n}\nfunction setAgentPanelMode(mode,a=cur){\n if(mode==='work')mode='tasks';\n agentPanelMode=mode;side.querySelectorAll('[data-mode]').forEach(b=>{const on=b.dataset.mode===mode;b.classList.toggle('active',on);b.setAttribute('aria-selected',on)});\n side.querySelectorAll('[data-pane]').forEach(p=>p.hidden=p.dataset.pane!==mode);\n if(mode==='chat'){const tr=document.getElementById('agentTranscript');if(tr)tr.scrollTop=tr.scrollHeight;const m=document.getElementById('agentMessage');if(m&&!m.disabled&&matchMedia('(pointer:fine)').matches)m.focus()}\n if(mode==='tasks'&&a)loadAgentTasks(a.id);\n if(mode==='files'&&a)loadAgentWorkFiles(a.id);\n}\nasync function loadAgentTasks(agentId){\n const list=document.getElementById('agentTaskList'),status=document.getElementById('agentTasksStatus');if(!list||!status)return;\n list.innerHTML='';status.textContent='Loading…';\n try{\n  const response=await fetch('/api/inbox?agent='+encodeURIComponent(agentId));\n  const data=await response.json();if(!response.ok)throw new Error(data.error||'Could not load assigned tasks');\n  status.textContent=data.length+' task(s)';{const c=document.getElementById('apTaskCount');if(c)c.textContent=data.filter(x=>!/^(done|complete|completed)$/i.test(x.status||'')).length||''}\n  if(!data.length){list.textContent='No assigned tasks yet.';return}\n  for(const task of data){\n   const card=document.createElement('div');card.className='agent-task-card';\n   const head=document.createElement('div');head.className='agent-task-head';\n   const title=document.createElement('strong');title.textContent=task.title||'Assigned task';\n   const state=document.createElement('span');state.className='agent-task-status';state.textContent=String(task.status||'queued').replace(/_/g,' ');\n   head.append(title,state);\n   const meta=document.createElement('small');meta.className='agent-task-meta';meta.textContent='From '+(task.assigned_by==='you'?'you':(task.assigned_by||'OFFIC8'))+' · '+(task.created_at?new Date(task.created_at).toLocaleString():'');\n   const instructions=document.createElement('p');instructions.textContent=task.instructions||'';\n   card.append(head,meta,instructions);\n   if(task.result){const details=document.createElement('details');const summary=document.createElement('summary');summary.textContent='View completed result';const result=document.createElement('div');result.className='agent-task-result';result.textContent=task.result;details.append(summary,result);card.append(details)}\n   if(task.error){const error=document.createElement('p');error.className='agent-task-error';error.textContent='Blocker: '+task.error;card.append(error)}\n   list.append(card);\n  }\n }catch(error){status.textContent='';list.textContent=error.message}\n}\nasync function loadAgentWorkFiles(agentId){\n const list=document.getElementById('agentFileList'),status=document.getElementById('agentFilesStatus');if(!list||!status)return;\n list.innerHTML='';status.textContent='Loading…';\n try{const r=await fetch('/api/work-files/'+encodeURIComponent(agentId));const data=await r.json();if(!r.ok)throw new Error(data.error||'Could not load files');status.textContent=data.length+' file(s)';{const c=document.getElementById('apFileCount');if(c)c.textContent=data.length||''}if(!data.length){list.textContent='No work files uploaded yet.';return}\n for(const file of data){const row=document.createElement('div');row.className='agent-file-row';const name=document.createElement('span');name.textContent=file.name+' · '+formatFileSize(file.size);const actions=document.createElement('div');const dl=document.createElement('button');dl.textContent='Download';dl.onclick=async()=>{dl.disabled=true;const oldLabel=dl.textContent;dl.textContent='Downloading…';try{const response=await fetch('/api/work-files/'+encodeURIComponent(agentId)+'/'+encodeURIComponent(file.id),{method:'GET',credentials:'same-origin'});if(!response.ok){let message='Download failed ('+response.status+').';try{const data=await response.json();message=data.error||message}catch{}throw new Error(message)}const blob=await response.blob();if(!blob.size)throw new Error('The stored file is empty.');const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=file.name||'offic8-file';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000)}catch(err){alert(err.message)}finally{dl.disabled=false;dl.textContent=oldLabel}};const del=document.createElement('button');del.textContent='Delete';del.onclick=async()=>{if(!confirm('Delete '+file.name+'?'))return;const x=await fetch('/api/work-files/'+encodeURIComponent(agentId)+'/'+encodeURIComponent(file.id),{method:'DELETE'});if(x.ok)loadAgentWorkFiles(agentId);else alert('Could not delete this file.')};if(/\\.(xlsx|xlsm|csv|tsv)$/i.test(file.name||'')){const rb=document.createElement('button');rb.textContent='📊 Report';rb.title='Make a PDF report from this workbook';rb.onclick=()=>RP.fromFile(agentId,file);actions.append(rb)}actions.append(dl,del);row.append(name,actions);list.append(row)}\n }catch(e){status.textContent='';list.textContent=e.message.includes('Admin sign-in')?'Sign in through Settings → API Management to manage work files.':e.message}\n}\nfunction formatFileSize(n){if(!Number.isFinite(+n))return '';const u=['B','KB','MB','GB'];let i=0,v=+n;while(v>=1024&&i<u.length-1){v/=1024;i++}return v.toFixed(i?1:0)+' '+u[i]}\n\nfunction saveAgentSettings(){localStorage.setItem('agent-bios',JSON.stringify(agentBios));localStorage.setItem('agent-map-state',JSON.stringify(mapState));pushSetting('agent-bios',agentBios);pushSetting('agent-map-state',mapState);rebuildAgents();draw(performance.now());}\nfunction renderAgentBios(){const el=document.getElementById('agentBioList');if(!el)return;el.innerHTML='';for(const r of R){const b=agentBios[r.id]||{};const card=document.createElement('div');card.className='agent-card';card.innerHTML=`<div class=\"agent-head\"><div><b>${r.name}</b><div style=\"opacity:.75;font-size:12px\">${r.title}</div></div><span class=\"badge\">${mapState[r.id]?'ON MAP':'OFF MAP'}</span></div><div class=\"settings-grid\" style=\"margin-top:10px\"><label class=\"settings-field\"><span>Profile picture</span><input data-media=\"profile\" type=\"file\" accept=\"image/png,image/jpeg,image/webp\"></label><label class=\"settings-field\"><span>Banner image</span><input data-media=\"banner\" type=\"file\" accept=\"image/png,image/jpeg,image/webp\"></label><label class=\"settings-field\"><span>Gemini voice</span><input data-k=\"gemini\" value=\"${b.gemini||''}\"></label><label class=\"settings-field\"><span>Voice ID</span><input data-k=\"voiceId\" value=\"${b.voiceId||''}\"></label><label class=\"settings-field\"><span>Voice presentation</span><select data-k=\"voicePresentation\"><option ${b.voicePresentation==='Masculine'?'selected':''}>Masculine</option><option ${b.voicePresentation==='Feminine'?'selected':''}>Feminine</option></select></label><label class=\"settings-field\" style=\"grid-column:1/-1\"><span>Traits / character configuration (appearance and personality)</span><textarea data-k=\"traits\">${b.traits||''}</textarea></label><label class=\"settings-field\" style=\"grid-column:1/-1\"><span>📋 Job bio: role, responsibilities, deliverables, boundaries, handoffs and style. The agent follows this as its instructions.</span><textarea data-k=\"bio\" rows=\"12\" style=\"min-height:220px\">${ofEsc(b.bio||AGENT_DEFAULTS[r.id]?.bioText||'')}</textarea></label><label class=\"settings-field\" style=\"grid-column:1/-1\"><span>Night-study focus topics (one per line; blank = defaults)</span><textarea data-k=\"learningFocus\" rows=\"3\" placeholder=\"${ofEsc((AGENT_DEFAULTS[r.id]?.learningFocus||[]).join('\\n'))}\">${ofEsc(b.learningFocus||'')}</textarea></label><div style=\"grid-column:1/-1\"><b style=\"font-size:13px\">🔊 Office audio lines</b><div class=\"bio-lines\">${AUDIO_EVENTS.map(e=>`<label>${ofEsc(AUDIO_LABELS[e]||e)}<input data-line=\"${e}\" maxlength=\"140\" value=\"${ofEsc(b.lines?.[e]||AGENT_DEFAULTS[r.id]?.lines?.[e]||'')}\"><button type=\"button\" data-playline=\"${e}\">▶ play</button></label>`).join('')}</div></div></div><div class=\"agent-actions\"><button class=\"primary\" data-action=\"save\">Save bio</button><button data-action=\"defaultbio\">↺ Use default job bio</button><button data-action=\"clips\">🔊 Save &amp; generate voice clips</button><span class=\"api-status\" data-clipstatus></span><button data-action=\"map\">${mapState[r.id]?'− Remove from map':'＋ Add to map'}</button></div>`;card.querySelectorAll('[data-k]').forEach(i=>i.addEventListener('input',()=>{b[i.dataset.k]=i.value}));card.querySelectorAll('[data-line]').forEach(i=>i.addEventListener('input',()=>{b.lines={...(b.lines||{}),[i.dataset.line]:i.value}}));card.querySelectorAll('[data-playline]').forEach(x=>x.onclick=()=>OfficeAudio.preview(r.id,x.dataset.playline).catch(()=>alert('No clip yet. Press “Save & generate voice clips”.')));card.querySelector('[data-action=\"defaultbio\"]').onclick=()=>{const t=card.querySelector('[data-k=\"bio\"]');if(AGENT_DEFAULTS[r.id]&&confirm('Replace this job bio with the detailed default?')){t.value=AGENT_DEFAULTS[r.id].bioText;b.bio=t.value}};card.querySelector('[data-action=\"clips\"]').onclick=async()=>{agentBios[r.id]=b;saveAgentSettings();await new Promise(res=>setTimeout(res,600));await ofGenerateClips(r.id,card.querySelector('[data-clipstatus]'));renderOfficeAudioCard()};card.querySelectorAll('[data-media]').forEach(inp=>inp.onchange=async()=>{const file=inp.files?.[0];if(!file)return;if(file.size>10*1024*1024){alert('Images must be 10 MB or smaller.');inp.value='';return}const kind=inp.dataset.media;inp.disabled=true;try{const res=await fetch('/api/agent-media/'+r.id+'/'+kind,{method:'PUT',headers:{'Content-Type':file.type},body:file});const d=await res.json();if(!res.ok)throw new Error(d.error||'Upload failed');b[kind+'Url']=d.url;agentBios[r.id]=b;saveAgentSettings();inp.parentElement.querySelector('span').textContent=(kind==='profile'?'Profile picture':'Banner image')+' · Uploaded';}catch(e){alert(e.message)}finally{inp.disabled=false}});\n card.querySelector('[data-action=save]').onclick=()=>{agentBios[r.id]=b;saveAgentSettings();renderAgentBios()};card.querySelector('[data-action=map]').onclick=()=>{mapState[r.id]=!mapState[r.id];saveAgentSettings();renderAgentBios()};el.append(card)}}\nconst SPRITE_ACTIONS=[['idle','Idle / standing'],['sit','Sit'],['walk','Walk'],['run','Run'],['work-pc','Work on PC'],['talk','Talk'],['drink-coffee','Drink coffee'],['wave','Wave'],['angry','Angry']];\n\nfunction animationFor(a){\n if(a.animationOverride&&a.animationUntil>Date.now())return a.animationOverride;\n if(a.pts&&a.pts.length)return a.status==='running'?'run':'walk';\n if(a.status==='working')return 'work-pc';\n if(a.status==='sitting')return 'sit';\n if(a.status==='drinking-coffee')return 'drink-coffee';\n if(a.bub&&a.bub.until>performance.now())return 'talk';\n return 'idle';\n}\nasync function loadSpriteConfig(){\n try{const r=await fetch('/api/sprite-config',{cache:'no-store'});if(r.ok){const text=await r.text();spriteConfigText=text;spriteConfig=JSON.parse(text);for(const id in spriteConfig)for(const action in spriteConfig[id])loadSpriteImage(id,action,spriteConfig[id][action].url||('/api/sprite/'+id+'/'+action))}}\n catch(e){console.warn('Sprite config unavailable',e)}\n}\nfunction loadSpriteImage(id,action,url){const im=new Image();im.onload=()=>{spriteImages[id+'|'+action]=im};im.src=url+'?v='+Date.now()}\n// Pick up sprite changes made elsewhere (another device, the app, an upload) without a reload.\n// The new image and its settings are swapped in together, so frames never use the wrong size.\nvar spriteConfigText=spriteConfigText||''; // var: loadSpriteConfig may run before this line\nasync function refreshSpriteConfig(){try{const r=await fetch('/api/sprite-config',{cache:'no-store'});if(!r.ok)return;const text=await r.text();if(!spriteConfigText){spriteConfigText=text;return}if(text===spriteConfigText)return;spriteConfigText=text;const next=JSON.parse(text);\n for(const id in next)for(const action in next[id]){const cfg=next[id][action],old=spriteConfig[id]?.[action];if(old&&JSON.stringify(old)===JSON.stringify(cfg))continue;const im=new Image();im.onload=()=>{(spriteConfig[id]||(spriteConfig[id]={}))[action]=cfg;spriteImages[id+'|'+action]=im};im.src=(cfg.url||('/api/sprite/'+id+'/'+action))+'?v='+Date.now()}}catch{}}\nsetInterval(refreshSpriteConfig,120000);document.addEventListener('visibilitychange',()=>{if(!document.hidden)refreshSpriteConfig()});\n// Single-animation uploader: frame size comes from the image itself (height = image height, width = image width ÷ frames).\n{let upW=0,upH=0;const fw=document.getElementById('spriteFrameW'),fh=document.getElementById('spriteFrameH'),fr=document.getElementById('spriteFrames'),ff=document.getElementById('spriteFile');\n const fill=()=>{if(!upW)return;const n=Math.max(1,+fr.value||1);fw.value=Math.round(upW/n);fh.value=upH};\n if(ff&&fw&&fh&&fr){ff.addEventListener('change',()=>{const f=ff.files[0];if(!f)return;const im=new Image();im.onload=()=>{upW=im.naturalWidth;upH=im.naturalHeight;const guess=Math.max(1,Math.round(upW/Math.max(1,upH*0.45)));fr.value=guess;fill();URL.revokeObjectURL(im.src)};im.src=URL.createObjectURL(f)});fr.addEventListener('input',fill)}}\nfunction initSpriteManager(){\n const agent=document.getElementById('spriteAgent'),action=document.getElementById('spriteAction');\n agent.innerHTML=R.map(r=>'<option value=\"'+r.id+'\">'+r.name+'</option>').join('');\n action.innerHTML=SPRITE_ACTIONS.map(x=>'<option value=\"'+x[0]+'\">'+x[1]+'</option>').join('');\n const fields=['spriteFrameW','spriteFrameH','spriteFrames','spriteFps','spriteScale'];\n function fill(){const id=agent.value,act=action.value,c=spriteConfig[id]?.[act]||{};document.getElementById('spriteFile').value='';document.getElementById('spriteFrameW').value=c.frameW||64;document.getElementById('spriteFrameH').value=c.frameH||64;document.getElementById('spriteFrames').value=c.frames||4;document.getElementById('spriteFps').value=c.fps||8;document.getElementById('spriteScale').value=c.scale||1;document.getElementById('spriteFacing').value=c.facing==='right'?'right':'left';renderSpriteActionList()}\n agent.onchange=fill;action.onchange=fill;fill();\n document.getElementById('uploadSprite').onclick=async()=>{\n  const file=document.getElementById('spriteFile').files[0];if(!file)return spriteMessage('Choose an image file first.');\n  const id=agent.value,act=action.value;if(!file.type.startsWith('image/'))return spriteMessage('Please choose an image file.');\n  const cfg={frameW:+document.getElementById('spriteFrameW').value,frameH:+document.getElementById('spriteFrameH').value,frames:+document.getElementById('spriteFrames').value,fps:+document.getElementById('spriteFps').value,scale:+document.getElementById('spriteScale').value,facing:document.getElementById('spriteFacing').value==='right'?'right':'left'};\n  if(!cfg.frameW||!cfg.frameH||!cfg.frames||!cfg.fps||!cfg.scale)return spriteMessage('Check the frame and animation values.');\n  spriteMessage('Uploading '+R.find(x=>x.id===id).name+' / '+act+'…');\n  try{const r=await fetch('/api/sprite/'+id+'/'+act,{method:'PUT',headers:{'content-type':file.type},body:file});if(!r.ok)throw new Error(await r.text());\n   cfg.url='/api/sprite/'+id+'/'+act;if(!spriteConfig[id])spriteConfig[id]={};spriteConfig[id][act]=cfg;\n   const cr=await fetch('/api/sprite-config',{method:'PUT',headers:{'content-type':'application/json'},body:JSON.stringify(spriteConfig)});if(!cr.ok)throw new Error('Image uploaded, but settings could not be saved.');\n   loadSpriteImage(id,act,cfg.url);spriteMessage('Saved to R2: '+R.find(x=>x.id===id).name+' — '+act+'.');renderSpriteActionList();\n  }catch(e){spriteMessage('Upload failed: '+e.message)}\n };\n document.getElementById('clearSprite').onclick=async()=>{const id=agent.value,act=action.value;try{const r=await fetch('/api/sprite/'+id+'/'+act,{method:'DELETE'});if(!r.ok)throw 0;delete spriteConfig[id]?.[act];delete spriteImages[id+'|'+act];await fetch('/api/sprite-config',{method:'PUT',headers:{'content-type':'application/json'},body:JSON.stringify(spriteConfig)});spriteMessage('Removed '+act+' for '+R.find(x=>x.id===id).name+'.');renderSpriteActionList()}catch{spriteMessage('Could not remove this animation.')}}\n document.getElementById('copySpritePrompt').onclick=async()=>{\n  const r=R.find(x=>x.id===agent.value),bio=agentBios[agent.value]||{},act=action.value;\n  const actionText={'idle':'standing naturally, subtle breathing and blinking','sit':'seated comfortably in a believable office chair','walk':'walking cycle with clear alternating leg positions','run':'running cycle with energetic alternating strides','work-pc':'seated at a computer, typing on a keyboard','talk':'speaking with natural hand and upper-body gestures','drink-coffee':'holding a coffee cup and taking a sip'}[act]||act;\n  const prompt='Create a production-ready 2D game character sprite sheet for OFFIC8. Character: '+r.name+'. Role: '+r.title+'. Character personality / visual notes: '+(bio.traits||bio.personality||'Keep the established character design consistent.')+'. Animation: '+act+' — '+actionText+'. Output exactly 4 equally sized animation frames in ONE horizontal row, read left to right. Transparent background (alpha), no scenery, no floor, no props except those essential to the action, no labels, no text, no borders, no shadows outside the character. Keep the full character completely inside every frame, same scale, same outfit, same proportions, same camera angle and lighting in all frames. Use a clean readable anime JRPG office-game style with crisp silhouette and consistent linework. Make the motion loop seamlessly from frame 4 back to frame 1. All frames must have identical canvas dimensions and spacing. Do not add extra frames or arrange in a grid.';\n  try{await navigator.clipboard.writeText(prompt);spriteMessage('Animation prompt copied for '+r.name+' — '+act+'.')}catch{const ta=document.createElement('textarea');ta.value=prompt;document.body.append(ta);ta.select();try{document.execCommand('copy');spriteMessage('Animation prompt copied.')}catch{spriteMessage('Clipboard unavailable. Please allow clipboard access.')}ta.remove()}\n };\n document.getElementById('previewSprite').onclick=()=>{const a=A[agent.value];if(!a)return spriteMessage('Add this character to the map first.');a.animationOverride=action.value;a.animationUntil=Date.now()+7000;spriteMessage('Previewing '+action.value+' on the map for 7 seconds.');showOffice()};\n}\nfunction spriteMessage(t){document.getElementById('spriteMsg').textContent=t}\nfunction renderSpriteActionList(){const el=document.getElementById('spriteActionList');if(!el)return;const id=document.getElementById('spriteAgent').value;el.innerHTML='';for(const [act,label] of SPRITE_ACTIONS){const cfg=spriteConfig[id]?.[act],card=document.createElement('div');card.className='agent-card';card.innerHTML='<b>'+label+'</b><div style=\"font-size:12px;opacity:.75\">'+(cfg?'Uploaded · '+(cfg.frames||1)+' frames · '+(cfg.fps||8)+' FPS':'Not uploaded — uses fallback')+'</div>';if(cfg){const im=spriteImages[id+'|'+act];if(im){const c=document.createElement('canvas');c.className='sprite-thumb';c.width=im.naturalWidth;c.height=im.naturalHeight;c.getContext('2d').drawImage(im,0,0);card.append(c)}}el.append(card)}}\nloadSpriteConfig();\ninitSpriteManager();\n// ===== 6-row sprite sheet import: chroma-key green, detect frames, align, save per action =====\nconst SHEET_ROWS=[['walk','Walking'],['wave','Waving'],['talk','Talking'],['work-pc','Sitting / typing'],['drink-coffee','Drinking coffee'],['angry','Angry']];\nlet sheetResult=null;\nfunction keyOutGreen(img,tol){const c=document.createElement('canvas');c.width=img.naturalWidth;c.height=img.naturalHeight;const x=c.getContext('2d',{willReadFrequently:true});x.drawImage(img,0,0);const d=x.getImageData(0,0,c.width,c.height),p=d.data,W=c.width,H=c.height;\n const samp=[[2,2],[W-3,2],[2,H-3],[W-3,H-3],[W>>1,2],[2,H>>1]].map(([i,j])=>{const o=(j*W+i)*4;return[p[o],p[o+1],p[o+2]]});const key=[0,1,2].map(k=>samp.reduce((s,v)=>s+v[k],0)/samp.length);\n for(let o=0;o<p.length;o+=4){const r=p[o],g=p[o+1],b=p[o+2],dist=Math.hypot(r-key[0],g-key[1],b-key[2]),greenish=g>90&&g>r*1.5&&g>b*1.3;\n  if(dist<tol||(greenish&&dist<tol*1.6&&g>140)){p[o+3]=0;continue}\n  if(dist<tol+30&&greenish){p[o+3]=Math.round(255*(dist-tol)/30)}\n  if(g>Math.max(r,b)+8&&greenish){p[o+1]=Math.round(Math.max(r,b)+8)}}\n x.putImageData(d,0,0);return {canvas:c,ctx:x,data:p,W,H}}\nfunction bands(occ,minGap,minSize){const out=[];let start=-1,gap=0;for(let i=0;i<occ.length;i++){if(occ[i]){if(start<0)start=i;gap=0}else if(start>=0){gap++;if(gap>=minGap){const end=i-gap;if(end-start+1>=minSize)out.push([start,end]);start=-1;gap=0}}}if(start>=0){let end=occ.length-1;while(end>start&&!occ[end])end--;if(end-start+1>=minSize)out.push([start,end])}return out}\nfunction sliceSheet(k,colsSel){const {W,H,data}=k,alpha=(i,j)=>data[(j*W+i)*4+3]>40;\n const rowH=H/6,rows=[];\n for(let r=0;r<6;r++){const y0=Math.floor(r*rowH),y1=Math.min(H-1,Math.floor((r+1)*rowH)-1);let frames=[];\n  if(colsSel==='auto'){const occ=new Array(W).fill(0);for(let i=0;i<W;i++)for(let j=y0;j<=y1;j+=2)if(alpha(i,j)){occ[i]=1;break}frames=bands(occ,Math.max(3,Math.round(W/200)),Math.round(W/60)).map(([a,b])=>[a,b])}\n  else{const n=+colsSel,cw=W/n;for(let c=0;c<n;c++)frames.push([Math.floor(c*cw),Math.floor((c+1)*cw)-1])}\n  const boxes=[];for(const [a,b] of frames){let t=1e9,bt=-1,l=1e9,rr=-1;for(let j=y0;j<=y1;j++)for(let i=a;i<=b;i++)if(alpha(i,j)){if(j<t)t=j;if(j>bt)bt=j;if(i<l)l=i;if(i>rr)rr=i}if(bt>=0&&(bt-t)>rowH*.25)boxes.push({x:l,y:t,w:rr-l+1,h:bt-t+1})}\n  rows.push(boxes)}\n return rows}\nfunction buildStrips(k,rows){const all=rows.flat();if(!all.length)return null;const fw=Math.max(...all.map(b=>b.w))+8,fh=Math.max(...all.map(b=>b.h))+6,out={};\n SHEET_ROWS.forEach(([act],ri)=>{const boxes=rows[ri];if(!boxes||!boxes.length)return;const c=document.createElement('canvas');c.width=fw*boxes.length;c.height=fh;const x=c.getContext('2d');boxes.forEach((b,fi)=>{x.drawImage(k.canvas,b.x,b.y,b.w,b.h,fi*fw+Math.round((fw-b.w)/2),fh-b.h-3,b.w,b.h)});out[act]={canvas:c,frames:boxes.length}});\n // derived actions\n if(out.walk)out.run={canvas:out.walk.canvas,frames:out.walk.frames,fps:12};\n if(out['work-pc'])out.sit=out['work-pc'];\n if(out.talk){const c=document.createElement('canvas');c.width=fw;c.height=fh;c.getContext('2d').drawImage(out.talk.canvas,0,0,fw,fh,0,0,fw,fh);out.idle={canvas:c,frames:1,fps:1}}\n return {fw,fh,out}}\nasync function previewSheet(){const f=document.getElementById('sheetFile').files[0],msg=document.getElementById('sheetMsg'),box=document.getElementById('sheetPreview'),btn=document.getElementById('sheetSave');sheetResult=null;btn.disabled=true;box.innerHTML='';if(!f)return;msg.textContent='Reading sheet…';\n const img=new Image();img.src=URL.createObjectURL(f);await img.decode().catch(()=>{});if(!img.naturalWidth){msg.textContent='That image could not be read.';return}\n const k=keyOutGreen(img,+document.getElementById('sheetTol').value),rows=sliceSheet(k,document.getElementById('sheetCols').value),res=buildStrips(k,rows);\n if(!res){msg.textContent='No characters found — is the background solid green? Try a higher removal strength.';return}\n sheetResult=res;btn.disabled=false;const counts=SHEET_ROWS.map(([a,l],i)=>l+': '+(rows[i]?.length||0)).join(' · ');msg.textContent='Found '+counts+'. Check the preview, then save.';\n for(const [act,label] of [...SHEET_ROWS.map(x=>[x[0],x[1]]),['idle','Idle (from talking)']]){const st=res.out[act];if(!st)continue;const wrap=document.createElement('div');wrap.className='sheet-row';const cap=document.createElement('b');cap.textContent=label+' · '+st.frames+' frame'+(st.frames>1?'s':'');const cv2=document.createElement('canvas');const h=72,sc=h/res.fh;cv2.width=Math.round(st.canvas.width*sc);cv2.height=h;cv2.getContext('2d').drawImage(st.canvas,0,0,cv2.width,h);wrap.append(cap,cv2);\n  const live=document.createElement('canvas');live.width=Math.round(res.fw*sc);live.height=h;live.className='sheet-live';let fi=0;const tick=()=>{if(!live.isConnected)return;const g2=live.getContext('2d');g2.clearRect(0,0,live.width,h);g2.drawImage(st.canvas,fi*res.fw,0,res.fw,res.fh,0,0,live.width,h);fi=(fi+1)%st.frames;setTimeout(tick,1000/(st.fps||8))};tick();wrap.append(live);box.append(wrap)}}\nasync function saveSheet(){if(!sheetResult)return;const id=document.getElementById('sheetAgent').value,msg=document.getElementById('sheetMsg'),btn=document.getElementById('sheetSave'),scale=+document.getElementById('sheetScale').value||1.25;btn.disabled=true;\n try{const done=[];for(const [act,st] of Object.entries(sheetResult.out)){if(act==='idle'&&spriteConfig[id]?.idle&&!sheetResult.idleFromSheet)continue; // keep a hand-made idle animation\n msg.textContent='Saving '+act+'…';const blob=await new Promise(r=>st.canvas.toBlob(r,'image/png'));const r=await fetch('/api/sprite/'+id+'/'+act,{method:'PUT',headers:{'content-type':'image/png'},body:blob});if(!r.ok)throw new Error(act+': '+(await r.text()).slice(0,120));if(!spriteConfig[id])spriteConfig[id]={};spriteConfig[id][act]={frameW:sheetResult.fw,frameH:sheetResult.fh,frames:st.frames,fps:st.fps||(act==='angry'?6:8),scale,facing:document.getElementById('sheetFacing').value==='right'?'right':'left',url:'/api/sprite/'+id+'/'+act};done.push(act)}\n  const cr=await fetch('/api/sprite-config',{method:'PUT',headers:{'content-type':'application/json'},body:JSON.stringify(spriteConfig)});if(!cr.ok)throw new Error('animations saved, but settings could not be saved');\n  for(const act of done)loadSpriteImage(id,act,spriteConfig[id][act].url);msg.textContent='Saved '+done.length+' animations for '+(R.find(r=>r.id===id)?.name||id)+'. They show on the map now.';if(typeof renderSpriteActionList==='function')renderSpriteActionList()}catch(e){msg.textContent='Save failed: '+e.message}finally{btn.disabled=false}}\n\n// Detailed 6-row sprite prompt, matched to the importer settings (frames per row, which way the art faces).\nconst SPRITE_LOOKS={barista:\"Messy dark-brown hair with soft side-swept bangs, warm brown eyes, friendly smile. White button-up shirt, collar open, sleeves rolled to the elbows. Dark-brown bib apron (knee length) with a small light coffee-cup logo on the chest, tie at the back. Black wristband on the left wrist. Slim black trousers. Dark-brown sneakers with white soles.\"};\nfunction spriteFrames(kind,n){const pick=(m)=>m[n]||m[6];const W={4:['right foot forward, heel touching down, left arm forward','passing: right leg straight under the body, left knee lifted','left foot forward, heel touching down, right arm forward','passing: left leg straight under the body, right knee lifted'],\n 5:['right foot forward, heel down','weight on right foot, body slightly lowered','passing: left knee lifted','left foot forward, heel down','passing: right knee lifted'],\n 6:['right foot forward, heel down, left arm swinging forward','weight shifts onto the right foot, body slightly lower','passing: right leg straight, left knee lifted, body at its highest','left foot forward, heel down, right arm swinging forward','weight shifts onto the left foot, body slightly lower','passing: left leg straight, right knee lifted, body at its highest'],\n 8:['right foot forward, heel down','right foot flat, body lowest','passing: left leg swinging through','left knee lifted, body highest','left foot forward, heel down','left foot flat, body lowest','passing: right leg swinging through','right knee lifted, body highest']};\n const G={wave:['standing relaxed, arms down','right hand rising to shoulder height','hand raised, palm open','hand waving outward','hand waving inward','hand waving outward again','hand lowering','back to relaxed'],\n talk:['mouth closed, hands relaxed','mouth open, one hand gesturing','mouth half open, small nod','both hands open, explaining','mouth closed, slight head tilt','mouth open, pointing gently forward','mouth half open, hand on chest','mouth closed, smiling'],\n sit:['sitting, forearms forward, fingers on the keys','typing, left hand pressing','typing, right hand pressing','both hands typing, eyes on the screen','small pause, slight smile','typing again','leaning a little closer','typing, satisfied nod'],\n drink:['holding the cup at chest height','lifting the cup','cup at the lips','sipping, eyes closed','sipping, small smile','lowering the cup','cup back at chest height','content, relaxed'],\n angry:['frowning, fists clenched','arms crossed, glaring','small stomp with the right foot','fists down, leaning forward, frown','anger mark above the head, cheeks puffed','arms crossed again, looking away','huff, shoulders up','calming down, still frowning']};\n const list=kind==='walk'?pick(W):G[kind];return Array.from({length:n},(_,i)=>'frame '+(i+1)+': '+(kind==='walk'?list[i%list.length]:list[Math.round(i*(list.length-1)/Math.max(1,n-1))])).join('; ')}\nfunction sixRowPrompt(id){const r=R.find(x=>x.id===id)||{name:id,title:''},bio=agentBios[id]||{},fem=(bio.voicePresentation||'')==='Feminine',who=fem?'young woman':'young man';\n const colsSel=document.getElementById('sheetCols')?.value,n=Math.max(4,Math.min(8,+colsSel||6)),facing=document.getElementById('sheetFacing')?.value==='right'?'RIGHT':'LEFT';\n const look=String(bio.appearance||SPRITE_LOOKS[id]||'').trim(),traits=String(bio.traits||'').trim().replace(/[.\\s]+$/,'');\n return ['Create ONE sprite sheet image for a 2D office game (OFFIC8). Draw the SAME single anime character in every frame. If a reference image of this character is attached, match it exactly (face, hair, outfit, colours, proportions).',\n '',\n 'CHARACTER: '+r.name+(r.title?' — '+r.title:'')+'. A '+who+' ('+(fem?'feminine':'masculine')+' presentation), full-size anime proportions (about 7 heads tall), NOT chibi, NOT super-deformed.',\n (look?'APPEARANCE LOCK (keep identical in all frames): '+look:'APPEARANCE: '+(traits||'keep the established design')+'. Decide every detail once (hair, eyes, outfit colours, shoes, accessories) and keep it identical in all frames.'),\n (traits&&look?'PERSONALITY / FEEL: '+traits:''),\n 'Avoid pure green (#00FF00) anywhere on the character, clothes or props (the green background is removed automatically); use darker or bluish greens instead if green is needed.',\n '',\n 'VIEW AND DIRECTION: side view, at most a slight 3/4 turn, facing '+facing+' in EVERY frame: face, chest and toes point to the '+facing.toLowerCase()+' edge of the image. Never mirror or turn the character around between frames. Same camera height and same distance in all frames.',\n 'STYLE: clean anime game sprite, soft cel shading, soft dark-brown or purple-brown linework (no thick black outlines), soft light from the upper left, a thin warm rim light. No drop shadows, no glow, no motion blur, no speed lines.',\n '',\n 'LAYOUT: exactly 6 rows × '+n+' columns = '+(6*n)+' frames on an even grid. Every cell the same size (about 256 × 384 px each, so the whole image is about '+(256*n)+' × 2304 px). The character is centred in each cell, the same height in every frame (the body fills about 85% of the cell height), feet on the same baseline in each row, full body from hair to shoes with a small margin. Leave clear green space between all frames and rows so nothing touches.',\n '',\n 'Row 1 — WALKING towards the '+facing.toLowerCase()+', a proper forward walk cycle, arms swinging opposite to the legs, body leaning very slightly forward ('+spriteFrames('walk',n)+').',\n 'Row 2 — WAVING hello with the hand nearest the viewer, feet still ('+spriteFrames('wave',n)+').',\n 'Row 3 — TALKING with small natural gestures, feet still ('+spriteFrames('talk',n)+').',\n 'Row 4 — SITTING AND TYPING on an INVISIBLE chair at an INVISIBLE desk: knees bent at hip height, forearms forward. Draw ONLY the character — no chair, desk, computer, keyboard or plant ('+spriteFrames('sit',n)+').',\n 'Row 5 — DRINKING COFFEE from a plain white cup (the only prop in the whole sheet) ('+spriteFrames('drink',n)+').',\n 'Row 6 — ANGRY but office-appropriate; a small red anger mark is fine ('+spriteFrames('angry',n)+').',\n '',\n 'BACKGROUND: one flat solid pure green (#00FF00) over the whole image. No floor, no shadows, no scenery, no furniture, no text, no numbers, no labels, no grid lines, no borders, no watermark.'].filter((x,i,a)=>x!==''||a[i-1]!=='').join('\\n')}\ndocument.getElementById('sheetPrompt').onclick=async()=>{const id=document.getElementById('sheetAgent').value,msg=document.getElementById('sheetMsg'),p=sixRowPrompt(id);try{await navigator.clipboard.writeText(p);msg.textContent='Prompt for '+(R.find(r=>r.id===id)?.name||id)+' copied ('+(Math.max(4,Math.min(8,+document.getElementById('sheetCols').value||6)))+' frames per row, facing '+(document.getElementById('sheetFacing').value==='right'?'right':'left')+'). Attach a picture of this character as a reference if you have one, generate, then upload the result here with the same settings.'}catch{const ta=document.createElement('textarea');ta.value=p;document.body.append(ta);ta.select();document.execCommand('copy');ta.remove();msg.textContent='Prompt copied.'}};\n(function initSheetImport(){const sel=document.getElementById('sheetAgent');if(!sel)return;sel.innerHTML=R.map(r=>'<option value=\"'+r.id+'\">'+r.name+'</option>').join('');for(const idf of ['sheetFile','sheetCols','sheetTol'])document.getElementById(idf).addEventListener('change',previewSheet);document.getElementById('sheetSave').onclick=saveSheet})();\n\nasync function loadOfficeMap(){const msg=document.getElementById('officeMapMsg');try{const r=await fetch('/api/map');if(r.status===404){msg.textContent='No custom map uploaded. Using the built-in office map.';return}if(!r.ok)throw new Error('Could not load map');const im=new Image();im.onload=()=>{officeMapImage=im;msg.textContent='Custom office map loaded.'};im.onerror=()=>{msg.textContent='Saved map could not be displayed.'};im.src='/api/map?v='+Date.now()}catch(e){msg.textContent='Map load unavailable: '+e.message}}\ndocument.getElementById('uploadOfficeMap').onclick=async()=>{const file=document.getElementById('officeMapFile').files[0],msg=document.getElementById('officeMapMsg');if(!file){msg.textContent='Choose an image first.';return}if(!['image/png','image/jpeg','image/webp'].includes(file.type)){msg.textContent='Use PNG, JPG, or WebP.';return}msg.textContent='Uploading map…';try{const r=await fetch('/api/map',{method:'PUT',headers:{'content-type':file.type},body:file});if(!r.ok)throw new Error(await r.text());await loadOfficeMap();msg.textContent='Map uploaded and saved to Cloudflare R2.'}catch(e){msg.textContent='Map upload failed: '+e.message}};\ndocument.getElementById('removeOfficeMap').onclick=async()=>{const msg=document.getElementById('officeMapMsg');try{const r=await fetch('/api/map',{method:'DELETE'});if(!r.ok)throw new Error(await r.text());officeMapImage=null;msg.textContent='Custom map removed. Built-in office map restored.'}catch(e){msg.textContent='Could not remove map: '+e.message}};\nloadOfficeMap();\nconst SKILL_AGENT_LIST=[['secretary','Secretary'],['analyst','Analyst'],['inspector','Inspector'],['developer','Developer'],['architect','Architect'],['barista','Barista'],['social','Social Media'],['transcriptionist','Transcriptionist'],['health','Health']];\nconst SKILL_ASSIGN_KEY='offic8-skill-assignments-v1';\nfunction renderSkillAssignments(){let saved={};try{saved=JSON.parse(localStorage.getItem(SKILL_ASSIGN_KEY)||'{}')}catch{}document.querySelectorAll('[data-skill-agents]').forEach(root=>{const skill=root.dataset.skillAgents;root.innerHTML=SKILL_AGENT_LIST.map(([id,label])=>'<label class=\"skill-agent\"><input type=\"checkbox\" value=\"'+id+'\" '+((saved[skill]||[]).includes(id)?'checked':'')+'> '+label+'</label>').join('')})}\nfunction saveSkillAssignments(){const saved={};document.querySelectorAll('[data-skill-agents]').forEach(root=>{saved[root.dataset.skillAgents]=[...root.querySelectorAll('input:checked')].map(x=>x.value)});localStorage.setItem(SKILL_ASSIGN_KEY,JSON.stringify(saved));pushSetting('skill-assignments',saved);document.getElementById('skillSaveStatus').textContent='Saved to OFFIC8 (all browsers). Skill instructions are catalogued; runtime enforcement is a separate integration step.'}\ndocument.getElementById('saveSkillAssignments').onclick=saveSkillAssignments;\nasync function serverSetting(key,fallbackLocalKey){try{const r=await fetch('/api/settings/kv/'+key);if(r.ok){const d=await r.json();if(d&&d.value!==undefined&&d.value!==null)return d.value}if(r.status===404&&fallbackLocalKey){const local=localStorage.getItem(fallbackLocalKey);if(local){await fetch('/api/settings/kv/'+key,{method:'PUT',headers:{'content-type':'application/json'},body:JSON.stringify({value:JSON.parse(local)})})}}}catch{}return null}\nfunction pushSetting(key,value){fetch('/api/settings/kv/'+key,{method:'PUT',headers:{'content-type':'application/json'},body:JSON.stringify({value})}).catch(()=>{})}\n(async()=>{const bios=await serverSetting('agent-bios','agent-bios');if(bios&&typeof bios==='object'){for(const id in bios)agentBios[id]={...(agentBios[id]||{}),...bios[id]};localStorage.setItem('agent-bios',JSON.stringify(agentBios));if(typeof renderAgentBios==='function')renderAgentBios()}\n const ms=await serverSetting('agent-map-state','agent-map-state');if(ms&&typeof ms==='object'){Object.assign(mapState,ms);localStorage.setItem('agent-map-state',JSON.stringify(mapState));rebuildAgents();if(typeof renderAgentBios==='function')renderAgentBios()}\n const sk=await serverSetting('skill-assignments',SKILL_ASSIGN_KEY);if(sk&&typeof sk==='object'){localStorage.setItem(SKILL_ASSIGN_KEY,JSON.stringify(sk));if(typeof renderSkillAssignments==='function')renderSkillAssignments()}})();\n\nrenderSkillAssignments();\nfunction setSettingsTab(tab){document.querySelectorAll('#settingsTabs button').forEach(b=>b.classList.toggle('on',b.dataset.st===tab));document.querySelectorAll('.settings-pane').forEach(p=>p.hidden=p.id!=='st-'+tab);if(tab==='agents'){renderAgentBios();renderOfficeAudioCard()}if(tab==='learning'){CUR.load();LC.load()}if(tab==='approvals')APV.load();if(tab==='reports')RP.load();if(tab==='api'){TG.load();PC.load()}if(tab==='skills'){renderSkillAssignments();SKL.load()}if(tab==='assets')renderSpriteActionList();if(tab==='api')loadApiRegistry();document.getElementById('tools').hidden=tab!=='edit';}\ndocument.querySelectorAll('#settingsTabs button').forEach(b=>b.onclick=()=>setSettingsTab(b.dataset.st));document.getElementById('openOfficeEditor').onclick=()=>{showOffice();((office3d&&setView3D(false)),editMode=true,document.body.classList.toggle('editing',true));document.getElementById('tools').hidden=false;document.getElementById('gear').classList.add('on');document.getElementById('gear').textContent='⚙ SETTINGS';setTimeout(fit,0)};\ndocument.getElementById('addAllAgents').onclick=()=>{for(const r of R)mapState[r.id]=true;saveAgentSettings();renderAgentBios()};document.getElementById('removeAllAgents').onclick=()=>{for(const r of R)mapState[r.id]=false;saveAgentSettings();renderAgentBios()};\n\nconst API_GROUPS=[['chat','💬 Chat models','Conversation, tasks and handoffs'],['image','🖼 Image models','Agents can create images (e.g. Imagen, Gemini image)'],['speech','🔊 Speech models','Agents can produce voice-overs (Gemini TTS)'],['video','🎬 Video models','Agents can create short clips (Veo) — takes minutes'],['document','📄 Document models','Agents create Word, Excel, PowerPoint and PDF files. Claude builds the file itself; Gemini (or another chat model) writes the content and OFFIC8 builds the file']];\nconst API_SUGGEST={chat:['groq/openai/gpt-oss-20b','gemini/gemini-2.5-flash','gemini/gemini-2.5-pro','openai/gpt-4o-mini','anthropic/claude-sonnet-4-5'],image:['gemini/imagen-4.0-generate-001','gemini/gemini-2.5-flash-image','openai/gpt-image-1'],speech:['gemini/gemini-2.5-flash-preview-tts','gemini/gemini-2.5-pro-preview-tts','openai/tts-1'],video:['gemini/veo-3.1-generate-preview','gemini/veo-3.1-lite-generate-preview','gemini/veo-3.0-generate-preview'],document:['anthropic/claude-sonnet-5-5','anthropic/claude-haiku-5-5']};\nlet apiAssign=[],apiKeys=[],apiHealth={},apiRoute={mode:'litellm'};\nconst GW_SUGGEST={chat:{groq:['openai/gpt-oss-20b','openai/gpt-oss-120b','llama-3.3-70b-versatile'],'google-ai-studio':['gemini-2.5-flash','gemini-2.5-pro'],openai:['gpt-4o-mini'],anthropic:['claude-sonnet-4-5']},image:{'google-ai-studio':['imagen-4.0-generate-001','gemini-2.5-flash-image'],openai:['gpt-image-1']},speech:{'google-ai-studio':['gemini-2.5-flash-preview-tts','gemini-2.5-pro-preview-tts'],openai:['tts-1']},video:{'google-ai-studio':['veo-3.1-generate-preview','veo-3.1-lite-generate-preview']},document:{'google-ai-studio':['gemini-3.5-flash-lite','gemini-2.5-flash','gemini-2.5-pro'],anthropic:['claude-sonnet-5-5','claude-haiku-5-5','claude-opus-5-5']}};\nconst API_AGENTS=[['secretary','Secretary'],['analyst','Analyst'],['inspector','Inspector'],['developer','Developer'],['architect','Architect'],['barista','Barista'],['social','Social Media'],['transcriptionist','Transcriptionist'],['health','Health']];\nlet apiRows=[];\nasync function apiReq(path,opts={}){const r=await fetch(path,{credentials:'same-origin',headers:{'content-type':'application/json',...(opts.headers||{})},...opts});const raw=await r.text();let d;try{d=raw?JSON.parse(raw):{}}catch{const title=raw.match(/<title[^>]*>(.*?)<\\/title>/i)?.[1]?.replace(/&amp;/g,'&').trim(),ray=raw.match(/Ray ID:\\s*([a-f0-9]+)/i)?.[1];d={error:'Cloudflare returned a non-JSON HTTP '+r.status+(title?' ('+title+')':'')+(ray?' · Ray ID '+ray:'')}}if(!r.ok)throw Error(d.error||'Request failed ('+r.status+')');return d}\nfunction apiEsc(v){return String(v??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c]))}\nasync function loadApiRegistry(){const auth=document.getElementById('apiAuth'),root=document.getElementById('apiRegistry');auth.textContent='Checking secure API access…';root.hidden=true;try{const s=await apiReq('/api/admin/status');if(s.authenticated){auth.innerHTML='<div class=\"agent-actions\"><span>🔒 Admin session active</span><button id=\"apiLogout\">Sign out</button></div>';document.getElementById('apiLogout').onclick=async()=>{await apiReq('/api/admin/logout',{method:'POST',body:'{}'});loadApiRegistry()};root.hidden=false;root.innerHTML='<small>Loading models from LiteLLM…</small>';apiRoute=await apiReq('/api/registry/route').catch(()=>({mode:'litellm'}));let d=[],regErr='';try{d=await apiReq('/api/registry')}catch(e){regErr=e.message}const [as,ks]=await Promise.all([apiReq('/api/registry/assignments').catch(()=>[]),apiReq('/api/registry/keys').catch(()=>[])]);apiRows=Array.isArray(d)?d:Array.isArray(d.items)?d.items:[];apiAssign=as;apiKeys=ks;renderApiRegistry(regErr)}else{root.hidden=true;renderApiAuth(s.setupRequired?'setup':'login')}}catch(e){auth.textContent='Secure registry unavailable: '+e.message}}\nfunction renderApiAuth(mode){const root=document.getElementById('apiAuth'),setup=mode==='setup',eye='<svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7-10-7-10-7Z\"/><circle cx=\"12\" cy=\"12\" r=\"3\"/></svg>',eyeOff='<svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><path d=\"m3 3 18 18M10.6 10.6a2 2 0 0 0 2.8 2.8\"/><path d=\"M9.9 5.2A11 11 0 0 1 12 5c6.4 0 10 7 10 7a15 15 0 0 1-3 3.8M6.2 6.2C3.5 8 2 12 2 12s3.6 7 10 7a10 10 0 0 0 4-.8\"/></svg>';const field=(name,label,autocomplete,min)=>'<label>'+label+'<span class=\"api-password-field\"><input name=\"'+name+'\" type=\"password\" autocomplete=\"'+autocomplete+'\" minlength=\"'+min+'\" required><button type=\"button\" class=\"api-password-toggle\" data-toggle-password=\"'+name+'\" aria-label=\"Show '+label.toLowerCase()+'\" title=\"Show password\">'+eye+'</button></span></label>';root.innerHTML='<h3>'+(setup?'Create OFFIC8 admin password':'Admin sign in')+'</h3><p class=\"api-hint\">'+(setup?'First-time setup. Create a strong password of at least 12 characters. This password protects OFFIC8 model configuration access.':'Sign in to manage provider chat models and agent assignments.')+'</p><form id=\"apiAuthForm\">'+field('password','Password',setup?'new-password':'current-password',setup?12:1)+(setup?field('confirm','Confirm password','new-password',12):'')+'<button type=\"submit\">'+(setup?'Create admin password':'Sign in')+'</button><div class=\"api-status\" id=\"apiAuthStatus\"></div></form>';root.querySelectorAll('[data-toggle-password]').forEach(button=>{button.onclick=()=>{const input=document.getElementById('apiAuthForm').elements[button.dataset.togglePassword],visible=input.type==='password';input.type=visible?'text':'password';button.innerHTML=visible?eyeOff:eye;button.setAttribute('aria-label',(visible?'Hide':'Show')+' '+(button.dataset.togglePassword==='confirm'?'confirmation password':'password'));button.title=visible?'Hide password':'Show password'}});document.getElementById('apiAuthForm').onsubmit=async e=>{e.preventDefault();const form=e.currentTarget,p=form.elements.password.value;if(setup&&p!==form.elements.confirm.value){document.getElementById('apiAuthStatus').textContent='Passwords do not match.';return}try{await apiReq('/api/admin/'+(setup?'setup':'login'),{method:'POST',body:JSON.stringify({password:p})});loadApiRegistry()}catch(err){document.getElementById('apiAuthStatus').textContent=err.message}}}\nfunction renderApiRegistry(regErr){const root=document.getElementById('apiRegistry');root.innerHTML='';renderApiRoute(root);if(regErr){const w=document.createElement('div');w.className='api-status';w.style.cssText='padding:10px;border:1px solid #e5a59b;border-radius:10px;background:#fbecea;color:#8a2f24;margin-bottom:12px';w.textContent='Could not load models from '+(apiRoute.mode==='gateway'?'OFFIC8':'LiteLLM')+': '+regErr+(apiRoute.mode==='gateway'?'':' — you can switch the model route to Cloudflare AI Gateway above.');root.append(w)}\n const top=document.createElement('div');top.className='api-top';top.innerHTML='<button class=\"primary\" id=\"apiHealthAll\">🩺 Check all models</button><span class=\"api-hint\" id=\"apiHealthNote\">'+(apiRoute.mode==='gateway'?'Sends a tiny test message to every chat model through the AI Gateway.':'Runs LiteLLM\\'s health check on every model (each check makes a small real request).')+'</span>';root.append(top);\n top.querySelector('#apiHealthAll').onclick=async()=>{const n=top.querySelector('#apiHealthNote');n.textContent='Checking every model…';try{const h=await apiReq('/api/registry/health');apiHealth={};for(const x of h.healthy||[])apiHealth[x.model]={ok:true};for(const x of h.unhealthy||[])apiHealth[x.model]={ok:false,error:x.error};n.textContent=(h.healthy||[]).length+' healthy · '+(h.unhealthy||[]).length+' failing · '+new Date().toLocaleTimeString();renderApiRegistry()}catch(e){n.textContent='Health check failed: '+e.message}};\n for(const [gid,title,hint] of API_GROUPS){const box=document.createElement('section');box.className='api-category';box.innerHTML='<h3>'+title+'</h3><p class=\"api-hint\">'+hint+'</p><div class=\"api-list\"></div><button class=\"api-add\">＋ Add '+title.replace(/^\\S+\\s/,'').replace(/s$/,'')+'</button>';const list=box.querySelector('.api-list'),rows=apiRows.filter(x=>(x.category==='agent'?'chat':x.category)===gid);if(!rows.length)list.innerHTML='<small>None registered yet.</small>';\n  for(const x of rows){const e=document.createElement('div');e.className='api-entry';const hk=apiHealth[x.alias]||apiHealth[x.model];const badge=hk?(hk.ok?'<span class=\"api-badge ok\">● healthy</span>':'<span class=\"api-badge bad\" title=\"'+apiEsc(hk.error||'')+'\">● failing</span>'):'';\n   e.innerHTML='<div class=\"api-entry-head\"><div><b>'+apiEsc(x.name)+'</b> '+badge+'<br><small>'+apiEsc((x.route==='gateway'?(x.provider+' · '):'')+(x.model||'No model'))+' · '+(x.route==='gateway'?'🔐 key stored in your AI Gateway':(x.hasKey?'🔐 key saved in LiteLLM':'⚠ no provider key'))+(x.route==='gateway'?' · agents use “'+apiEsc(x.alias)+'”':'')+'</small><br><small>Used by: '+apiEsc((x.agents||[]).map(a=>{const[id,rest]=a.split(' ');return (R.find(r=>r.id===id)?.name||id)+(rest?' '+rest:'')}).join(', ')||'no agent yet')+'</small></div><div class=\"agent-actions\"><button data-test>Test</button><button data-edit>Edit</button><button data-del>Delete</button></div></div><div class=\"api-status\"></div>';\n   e.querySelector('[data-test]').onclick=async()=>{const st=e.querySelector('.api-status');st.textContent='Testing…';try{const r=await apiReq('/api/registry/'+encodeURIComponent(x.id)+'/test',{method:'POST',body:'{}'});st.textContent=(r.healthy===null?'ℹ️ ':'✅ ')+(r.message||'Working')}catch(err){st.textContent='❌ '+err.message}};\n   e.querySelector('[data-edit]').onclick=()=>apiForm(box,gid,x);\n   e.querySelector('[data-del]').onclick=async()=>{if(confirm('Delete '+x.name+' from LiteLLM? Agents using it lose this model (their backup, if any, takes over only for requests already set up with it).')){try{await apiReq('/api/registry/'+encodeURIComponent(x.id),{method:'DELETE'});loadApiRegistry()}catch(err){e.querySelector('.api-status').textContent=err.message}}};list.append(e)}\n  box.querySelector('.api-add').onclick=()=>apiForm(box,gid,null);root.append(box)}\n renderApiAssignments(root);renderApiKeys(root)}\nfunction renderApiRoute(root){const gw=apiRoute.mode==='gateway',box=document.createElement('section');box.className='api-category api-route';\n box.innerHTML='<h3>🛣 Model route</h3><p class=\"api-hint\">Choose where OFFIC8 sends model requests. <b>Cloudflare AI Gateway</b> needs no server or database: your provider keys are stored in the gateway (BYOK) and every request is tagged with the agent name in the gateway logs. <b>LiteLLM</b> uses your Cloud Run gateway and its Neon database.</p><div class=\"api-grid\"><label>Route<select name=\"mode\"><option value=\"gateway\">Cloudflare AI Gateway</option><option value=\"litellm\">LiteLLM (Cloud Run)</option></select></label><label>Cloudflare account ID<input name=\"accountId\" placeholder=\"32 characters, from your dashboard\" value=\"'+apiEsc(apiRoute.accountId||'')+'\"></label><label>Gateway name<input name=\"gatewayId\" placeholder=\"offic8\" value=\"'+apiEsc(apiRoute.gatewayId||'')+'\"></label></div><div class=\"api-route-checks\"></div><div class=\"agent-actions\"><button class=\"primary\" data-save-route>Save route</button></div><div class=\"api-status\"></div>';\n box.querySelector('[name=mode]').value=gw?'gateway':'litellm';\n const checks=box.querySelector('.api-route-checks'),ok=(c,t)=>'<span class=\"api-badge '+(c?'ok':'bad')+'\">'+(c?'✓':'✗')+' '+t+'</span>';\n checks.innerHTML=ok(apiRoute.hasToken,'CF_AIG_TOKEN secret on the Worker')+' '+ok(/^[a-f0-9]{32}$/i.test(apiRoute.accountId||''),'Account ID')+' '+ok(!!apiRoute.gatewayId,'Gateway name')+' <span class=\"api-badge\">Current: '+(gw?'Cloudflare AI Gateway':'LiteLLM')+'</span>';\n box.querySelector('[data-save-route]').onclick=async()=>{const st=box.querySelector('.api-status'),v=n=>box.querySelector('[name='+n+']').value.trim();st.textContent='Saving…';try{await apiReq('/api/registry/route',{method:'PUT',body:JSON.stringify({mode:v('mode'),accountId:v('accountId'),gatewayId:v('gatewayId')})});loadApiRegistry()}catch(e){st.textContent=e.message}};\n root.append(box)}\nfunction apiFormGw(box,gid,x){box.querySelector('.api-form')?.remove();const form=document.createElement('div');form.className='api-form';const provs=Object.keys(GW_SUGGEST[gid]),registered=new Set(apiRows.map(r=>r.alias)),wanted=[...new Set(apiAssign.filter(a=>a.kind===gid).flatMap(a=>[a.model_name,a.fallback_model]).filter(m=>m&&!registered.has(m)))];\n form.innerHTML='<div class=\"api-grid\"><label>Display name<input name=\"name\" value=\"'+apiEsc(x?.name||'')+'\" placeholder=\"e.g. Groq GPT-OSS 20B\"></label><label>Provider<select name=\"provider\">'+provs.map(p=>'<option value=\"'+p+'\">'+(apiRoute.providers?.[p]||p)+'</option>').join('')+'</select></label><label>Provider model ID<input name=\"model\" list=\"gwSug-'+gid+'\" value=\"'+apiEsc(x?.model||'')+'\"><datalist id=\"gwSug-'+gid+'\"></datalist></label>'+(x?'':'<label>Name agents use<input name=\"alias\" list=\"gwAlias-'+gid+'\" placeholder=\"e.g. grok-analyst\"><datalist id=\"gwAlias-'+gid+'\">'+wanted.map(a=>'<option value=\"'+apiEsc(a)+'\">').join('')+'</datalist></label>')+'</div><p class=\"api-hint\">No key here — the provider key is stored in your Cloudflare AI Gateway (Provider keys, alias “default”).'+(wanted.length?' Agents are already assigned to: <b>'+wanted.map(apiEsc).join(', ')+'</b> — reuse one of these names so their assignments work immediately.':'')+'</p><div class=\"agent-actions\"><button class=\"primary\" data-save>Save</button><button data-cancel>Cancel</button></div><div class=\"api-status\"></div>';\n const ps=form.querySelector('[name=provider]'),fill=()=>{form.querySelector('datalist[id^=gwSug]').innerHTML=(GW_SUGGEST[gid][ps.value]||[]).map(m=>'<option value=\"'+m+'\">').join('')};if(x?.provider)ps.value=x.provider;ps.onchange=fill;fill();\n form.querySelector('[data-cancel]').onclick=()=>form.remove();\n form.querySelector('[data-save]').onclick=async()=>{const v=n=>form.querySelector('[name='+n+']')?.value.trim()||'',st=form.querySelector('.api-status'),payload={category:gid,name:v('name'),provider:v('provider'),model:v('model'),alias:v('alias')};if(!payload.name||!payload.model){st.textContent='Display name and model ID are required.';return}st.textContent='Saving…';try{await apiReq(x?'/api/registry/'+encodeURIComponent(x.id):'/api/registry',{method:x?'PUT':'POST',body:JSON.stringify(payload)});loadApiRegistry()}catch(e){st.textContent=e.message}};box.append(form);form.querySelector('[name=name]').focus()}\nfunction renderApiAccess(root){const off=(apiKeys&&apiKeys.access)||{},box=document.createElement('section');box.className='api-category';box.innerHTML='<h3>🔌 Agent access</h3><p class=\"api-hint\">Switch an agent off to stop all of its model calls without touching the others. Spend per agent shows in your AI Gateway logs: every request carries metadata <code>agent</code>.</p><div class=\"api-list\"></div>';const list=box.querySelector('.api-list');\n for(const a of R.filter(r=>!r.inactive)){const blocked=off[a.id]===false,e=document.createElement('div');e.className='api-entry';e.innerHTML='<div class=\"api-entry-head\"><div><b>'+apiEsc(a.name)+'</b> '+(blocked?'<span class=\"api-badge bad\">● switched off</span>':'<span class=\"api-badge ok\">● on</span>')+'</div><div class=\"agent-actions\"><button data-tog>'+(blocked?'Switch on':'Switch off')+'</button></div></div><div class=\"api-status\"></div>';\n  e.querySelector('[data-tog]').onclick=async()=>{try{await apiReq('/api/registry/keys/'+a.id+'/'+(blocked?'unblock':'block'),{method:'POST',body:'{}'});apiKeys=await apiReq('/api/registry/keys');renderApiRegistry()}catch(err){e.querySelector('.api-status').textContent=err.message}};list.append(e)}root.append(box)}\nfunction apiAliasOf(x){return x.alias||x.model_name||slugName(x.name)}\nfunction slugName(v){return String(v||'').toLowerCase().replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'').slice(0,48)}\nfunction renderApiAssignments(root){const box=document.createElement('section');box.className='api-category';box.innerHTML='<h3>🧩 Agent model assignments</h3><p class=\"api-hint\">Pick each agent\\'s main model per job, and a <b>backup</b> that is used automatically when the main one fails or is down. Agents only get image / speech / video abilities when a model is assigned here.</p><div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Agent</th>'+API_GROUPS.map(g=>'<th>'+g[1].split(' ')[0]+' '+g[1].split(' ')[1]+'</th>').join('')+'</tr></thead><tbody></tbody></table></div><div class=\"api-status\" id=\"apiAssignStatus\"></div>';\n const tb=box.querySelector('tbody'),byKind=k=>apiRows.filter(x=>(x.category==='agent'?'chat':x.category)===k);\n for(const a of R.filter(r=>!r.inactive)){const tr=document.createElement('tr');tr.innerHTML='<td><b>'+apiEsc(a.name)+'</b></td>';\n  for(const [k] of API_GROUPS){const cur=apiAssign.find(x=>x.agent_id===a.id&&x.kind===k)||{};const opts=byKind(k);const sel=(v,ph)=>'<option value=\"\">'+ph+'</option>'+opts.map(o=>{const al=apiAliasOf(o);return '<option value=\"'+apiEsc(al)+'\" '+(al===v?'selected':'')+'>'+apiEsc(o.name)+'</option>'}).join('');\n   const td=document.createElement('td');td.innerHTML=opts.length?'<select data-main title=\"Main model\">'+sel(cur.model_name,'— none —')+'</select><select data-fb title=\"Backup model\">'+sel(cur.fallback_model,'no backup')+'</select>':'<small style=\"opacity:.55\">add a model first</small>';\n   if(opts.length){const save=async()=>{const st=document.getElementById('apiAssignStatus');const main=td.querySelector('[data-main]').value,fb=td.querySelector('[data-fb]').value;st.textContent='Saving '+a.name+' · '+k+'…';try{const r=await apiReq('/api/registry/assignments',{method:'PUT',body:JSON.stringify({agent:a.id,kind:k,model:main,fallback:fb})});apiAssign=apiAssign.filter(x=>!(x.agent_id===a.id&&x.kind===k));if(main)apiAssign.push({agent_id:a.id,kind:k,model_name:main,fallback_model:fb||null});st.textContent=r.note||('Saved '+a.name+' · '+k+'.')}catch(e){st.textContent=e.message}};td.querySelector('[data-main]').onchange=save;td.querySelector('[data-fb]').onchange=save}\n   tr.append(td)}tb.append(tr)}\n root.append(box)}\nfunction renderApiKeys(root){if(apiRoute.mode==='gateway')return renderApiAccess(root);const box=document.createElement('section');box.className='api-category';box.innerHTML='<h3>🔑 Per-agent keys</h3><p class=\"api-hint\">Give an agent its own LiteLLM virtual key, limited to the models assigned to it. Spending is then tracked per agent in LiteLLM, and you can switch one agent off without touching the others. Agents without a key use the shared gateway key. Keys are stored encrypted and never shown.</p><div class=\"api-list\"></div>';const list=box.querySelector('.api-list');\n for(const a of R.filter(r=>!r.inactive)){const k=apiKeys.find(x=>x.agent_id===a.id);const e=document.createElement('div');e.className='api-entry';e.innerHTML='<div class=\"api-entry-head\"><div><b>'+apiEsc(a.name)+'</b> '+(k?(k.blocked?'<span class=\"api-badge bad\">● switched off</span>':'<span class=\"api-badge ok\">● own key '+apiEsc(k.key_hint||'')+'</span>'):'<span class=\"api-badge\">shared key</span>')+(k?'<br><small>Allowed: '+apiEsc((k.models||[]).join(', ')||'—')+'</small>':'')+'</div><div class=\"agent-actions\">'+(k?'<button data-rot>Rotate</button><button data-tog>'+(k.blocked?'Switch on':'Switch off')+'</button><button data-rm>Remove</button>':'<button data-gen>Create key</button>')+'</div></div><div class=\"api-status\"></div>';\n  const st=e.querySelector('.api-status'),act=async(fn,msg)=>{st.textContent=msg;try{await fn();apiKeys=await apiReq('/api/registry/keys');renderApiRegistry()}catch(err){st.textContent=err.message}};\n  e.querySelector('[data-gen]')&&(e.querySelector('[data-gen]').onclick=()=>act(()=>apiReq('/api/registry/keys/'+a.id,{method:'POST',body:'{}'}),'Creating key in LiteLLM…'));\n  e.querySelector('[data-rot]')&&(e.querySelector('[data-rot]').onclick=()=>confirm('Replace '+a.name+'\\'s key with a new one? The old key stops working.')&&act(()=>apiReq('/api/registry/keys/'+a.id,{method:'POST',body:'{}'}),'Rotating…'));\n  e.querySelector('[data-tog]')&&(e.querySelector('[data-tog]').onclick=()=>act(()=>apiReq('/api/registry/keys/'+a.id+'/'+(k.blocked?'unblock':'block'),{method:'POST',body:'{}'}),k.blocked?'Switching on…':'Switching off…'));\n  e.querySelector('[data-rm]')&&(e.querySelector('[data-rm]').onclick=()=>confirm('Delete '+a.name+'\\'s own key? It will go back to the shared key.')&&act(()=>apiReq('/api/registry/keys/'+a.id,{method:'DELETE'}),'Removing…'));\n  list.append(e)}root.append(box)}\nfunction apiForm(box,gid,x){if(apiRoute.mode==='gateway')return apiFormGw(box,gid,x);box.querySelector('.api-form')?.remove();const form=document.createElement('div');form.className='api-form';const dl='apiSug-'+gid;\n form.innerHTML='<div class=\"api-grid\"><label>Display name<input name=\"name\" required value=\"'+apiEsc(x?.name)+'\" placeholder=\"e.g. Gemini Imagen 4\"></label><label>Provider<input name=\"provider\" required value=\"'+apiEsc(x?.provider||'gemini')+'\" placeholder=\"gemini, groq, openai, anthropic…\"></label><label>Provider model ID<input name=\"model\" required list=\"'+dl+'\" value=\"'+apiEsc(x?.model)+'\" placeholder=\"'+apiEsc(API_SUGGEST[gid][0])+'\"><datalist id=\"'+dl+'\">'+API_SUGGEST[gid].map(m=>'<option value=\"'+m+'\">').join('')+'</datalist></label><label>Provider API key<input name=\"key\" type=\"password\" autocomplete=\"new-password\" placeholder=\"'+(x?.hasKey?'Saved — enter only to replace':'Paste the provider API key')+'\"></label></div><p class=\"api-hint\">The key is sent once to LiteLLM, which stores it encrypted. Assign the model to agents in the table below.</p><div class=\"agent-actions\"><button class=\"primary\" data-save>Save</button><button data-cancel>Cancel</button></div><div class=\"api-status\"></div>';\n form.querySelector('[data-cancel]').onclick=()=>form.remove();\n form.querySelector('[data-save]').onclick=async()=>{const val=n=>form.querySelector('[name='+n+']')?.value.trim()||'';const payload={category:gid,name:val('name'),provider:val('provider'),model:val('model'),key:val('key')};const st=form.querySelector('.api-status');if(!payload.name||!payload.provider||!payload.model){st.textContent='Name, provider and model ID are required.';return}if(!x&&!payload.key){st.textContent='Paste the provider API key.';return}st.textContent='Saving to LiteLLM…';try{await apiReq(x?'/api/registry/'+encodeURIComponent(x.id):'/api/registry',{method:x?'PUT':'POST',body:JSON.stringify(payload)});loadApiRegistry()}catch(err){st.textContent=err.message}};box.append(form);form.querySelector('[name=name]').focus()}\n// Main navigation removed: the world is the default view and the single Edit button opens Settings.\nfunction showOffice(){\n  document.getElementById('office').hidden=false;\n  document.getElementById('settings').hidden=true;\n  document.getElementById('post').hidden=true;\n  document.getElementById('inbox').hidden=true;\n  document.getElementById('chips').hidden=false;\n  renderCommandCenter();\n  setTimeout(fit,0);\n}\nfunction showSettings(){\n  document.getElementById('office').hidden=true;\n  document.getElementById('settings').hidden=false;\n  document.getElementById('post').hidden=true;\n  document.getElementById('inbox').hidden=true;\n  document.getElementById('chips').hidden=true;\n  side.classList.remove('open');\n  setSettingsTab('edit');\n}\n\nasync function loadPost(){const el=document.getElementById('post');try{const d=await(await fetch('/api/deliverables')).json();el.innerHTML=d.length?'':'<p>No deliverables yet.</p>';d.forEach(x=>{const e=document.createElement('div');e.className='item';e.innerHTML=`<b>${x.title||x.kind}</b> · ${x.agent_id} · v${x.version} · <i>${x.status}</i><div class=\"row\"><button>Approve</button><button>Revise</button>${x.r2_key?`<a href=\"/api/files/${encodeURIComponent(x.r2_key)}\" download><button>Download</button></a>`:''}</div>`;const[b1,b2]=e.querySelectorAll('button');b1.onclick=async()=>{await fetch(`/api/deliverables/${x.id}/approve`,{method:'POST'});loadPost()};b2.onclick=async()=>{const n=prompt('What should change?');if(n){await fetch(`/api/deliverables/${x.id}/revise`,{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({notes:n})});loadPost()}};el.append(e)})}catch{el.innerHTML='<p>Post Production appears here when the API is connected (demo mode now).</p>'}}\nasync function loadInbox(){const el=document.getElementById('inbox');try{const d=await(await fetch('/api/inbox')).json();el.innerHTML=d.length?'':'<p>Inbox is empty.</p>';d.forEach(m=>{const e=document.createElement('div');e.className='item';e.textContent=m.sender+': '+m.body;el.append(e)})}catch{el.innerHTML='<p>Inbox appears here when the API is connected (demo mode now).</p>'}}\n// live world over WebSocket (server drives movement/bubbles); falls back to demo mode\ntry{const ws=new WebSocket((location.protocol==='https:'?'wss://':'ws://')+location.host+'/ws');\n ws.onopen=()=>{live.on=true;document.getElementById('mode').textContent='live'};ws.onclose=()=>{live.on=false;document.getElementById('mode').textContent='demo mode'};\n ws.onmessage=e=>{const m=JSON.parse(e.data),a=A[m.agent];if(m.t==='move'&&a&&O.nodes[m.to]){a.status='wander';go(a,spread(a,P(m.to)))}\n  if(m.t==='bubble'&&a)say(a,m.text,m.real,m.ms,m.delay||0);if(m.t==='status'&&a){a.status=m.status;if(m.status==='working')go(a,O.desks[a.id]||a.at);if(m.bubble)say(a,m.bubble.text,m.bubble.real,m.bubble.ms)}}}catch{}\n\n// ===== Office editor: move/resize rooms, add/remove doors, paint/erase walkable paths =====\nconst snap5=v=>Math.round(v/5)*5,clp=(v,a,b)=>Math.max(a,Math.min(b,v)),tmsg=t=>document.getElementById('tmsg').textContent=t;\nconst snapshot=()=>JSON.stringify({style:O.style||'village',rooms:O.rooms.map(r=>({id:r.id,label:r.label,x:r.x,y:r.y,w:r.w,h:r.h,doors:r.doors,open:!!r.open,color:r.color})),furniture:O.furniture,nodes:O.nodes,waypoints:O.waypoints||[],roads:O.roads,cross:O.cross,decor:O.decor,scene:O.scene,desks:O.desks,spots:O.spots,pa:[...ED.pa],pd:[...ED.pd]});\nfunction applyLayout(s){const L=typeof s==='string'?JSON.parse(s):s;const style=L.style||'village',base=style==='office'?OFFICE_STARTER:VILLAGE_STARTER;O.style=style;for(const k of BASE_KEYS)O[k]=JSON.parse(JSON.stringify(L[k]||base[k]));if(L.rooms)O.rooms=L.rooms.map(lr=>({...(O.rooms.find(x=>x.id===lr.id)||{}),...lr,doors:lr.doors||[]}));ED.sel=null;ED.selF=null;\n if(L.furniture)O.furniture=L.furniture;if(L.waypoints)O.waypoints=L.waypoints;else O.waypoints=[];O.nodes=JSON.parse(JSON.stringify(base.nodes));if(L.nodes)for(const k in L.nodes)O.nodes[k]=L.nodes[k];ED.pa=new Set(L.pa||[]);ED.pd=new Set(L.pd||[]);buildNav()}\nconst DEFAULT_LAYOUT=snapshot();\nconst pushUndo=()=>{ED.undo.push(snapshot());if(ED.undo.length>40)ED.undo.shift()};\nconst roomAt=(x,y)=>[...O.rooms].reverse().find(r=>x>=r.x&&x<=r.x+r.w&&y>=r.y&&y<=r.y+r.h);\nconst spotAt=(x,y)=>[...O.furniture].reverse().find(f=>f.placed&&x>=f.x-4&&x<=f.x+f.w+4&&y>=f.y-4&&y<=f.y+f.h+4);\nfunction setTool(t){ED.tool=t;document.querySelectorAll('#tools [data-tool]').forEach(x=>x.classList.toggle('on',x.dataset.tool===t))}\nfunction startSpotDrag(f,x,y){ED.selF=f;ED.sel=null;pushUndo();const tol=Math.max(10,14/cam.z);if(Math.abs(x-(f.x+f.w))<tol&&Math.abs(y-(f.y+f.h))<tol)ED.drag={k:'fresize',f,o:{w:f.w,h:f.h}};else ED.drag={k:'fmove',f,x0:x,y0:y,o:{x:f.x,y:f.y}}}\nfunction roomGrab(x,y){const tol=Math.max(22,28/cam.z),et=Math.max(10,14/cam.z);let best=null,bd=1e9;for(const r of O.rooms){if(r.open)continue;for(const[c,cx,cy]of[['tl',r.x,r.y],['tr',r.x+r.w,r.y],['bl',r.x,r.y+r.h],['br',r.x+r.w,r.y+r.h]]){const d=Math.hypot(x-cx,y-cy);if(d<bd&&d<tol){bd=d;best={r,c}}}}if(best)return best;\n for(const r of O.rooms){if(r.open)continue;const inX=x>r.x+8&&x<r.x+r.w-8,inY=y>r.y+8&&y<r.y+r.h-8;for(const[c,d]of[['t',inX?Math.abs(y-r.y):1e9],['b',inX?Math.abs(y-r.y-r.h):1e9],['l',inY?Math.abs(x-r.x):1e9],['r',inY?Math.abs(x-r.x-r.w):1e9]])if(d<et&&d<bd){bd=d;best={r,c}}}return best}\nfunction doorGrab(x,y){const tol=Math.max(12,16/cam.z);let best=null,bd=1e9;for(const r of O.rooms){if(r.open)continue;for(const d of r.doors){const e=Math.hypot(x-d[0],y-d[1]);if(e<tol&&e<bd){bd=e;best={r,d}}}}return best}\nconst PAL=['#e6d3b3','#dfe6ef','#e1f1ef','#e6d6e6','#d9e4ee','#e0d8ee','#f0d9bd','#dde9e6'];\nconst edgeOf=(r,d)=>{const c=[['t',Math.abs(d[1]-r.y)],['b',Math.abs(d[1]-r.y-r.h)],['l',Math.abs(d[0]-r.x)],['r',Math.abs(d[0]-r.x-r.w)]];return c.sort((a,b)=>a[1]-b[1])[0][0]};\nconst placeOn=(r,e,d)=>e==='t'?[clp(d[0],r.x+24,r.x+r.w-24),r.y]:e==='b'?[clp(d[0],r.x+24,r.x+r.w-24),r.y+r.h]:e==='l'?[r.x,clp(d[1],r.y+24,r.y+r.h-24)]:[r.x+r.w,clp(d[1],r.y+24,r.y+r.h-24)];\nfunction paintAt(x,y){const b=ED.brush-1,ci=Math.floor(x/CS),cj=Math.floor(y/CS),add=ED.tool==='paint';for(let j=cj-b;j<=cj+b;j++)for(let i=ci-b;i<=ci+b;i++){if(i<0||j<0||i>=GW||j>=GH)continue;const k=j*GW+i;if(add){wk[k]=1;ED.pa.add(k);ED.pd.delete(k)}else{wk[k]=0;ED.pd.add(k);ED.pa.delete(k)}}}\nfunction edDown(x,y){const t=ED.tool;\n if(t==='move'||t==='resize'||t==='chair'||t==='table'||t==='toilet'||t==='addroom'){\n  const sp=spotAt(x,y);if(sp)return startSpotDrag(sp,x,y);\n  if(t==='chair'||t==='table'||t==='toilet')return;\n  if(t!=='addroom'){const dg=doorGrab(x,y);if(dg){ED.selF=null;ED.sel=dg.r;pushUndo();ED.drag={k:'door',r:dg.r,d:dg.d};return}}\n  const g=roomGrab(x,y);\n  if(g&&(t!=='addroom'||roomAt(x,y))){ED.selF=null;ED.sel=g.r;pushUndo();const r=g.r;ED.drag={k:'resize',r,c:g.c,o:{x:r.x,y:r.y,w:r.w,h:r.h},de:r.doors.map(d=>[edgeOf(r,d),[...d]])};return}\n  const r=roomAt(x,y);\n  if(r){ED.selF=null;ED.sel=r;pushUndo();const inR=(px,py)=>px>=r.x&&px<=r.x+r.w&&py>=r.y&&py<=r.y+r.h;\n   ED.drag={k:'move',x0:x,y0:y,r,o:{x:r.x,y:r.y,doors:r.doors.map(d=>[...d])},fu:O.furniture.filter(f=>inR(f.x+f.w/2,f.y+f.h/2)).map(f=>({f,x:f.x,y:f.y})),nd:Object.values(O.nodes).filter(n=>inR(n.x,n.y)).map(n=>({n,x:n.x,y:n.y}))};return}\n  if(t==='addroom'){ED.selF=null;pushUndo();ED.drag={k:'add',x0:x,y0:y,r:null};return}\n  ED.sel=null;ED.selF=null;return}\n if(t==='paint'||t==='erase'){pushUndo();ED.drag={k:'paint'};paintAt(x,y)}}\nfunction edMove(x,y){const d=ED.drag;if(!d)return;\n if(d.k==='move'){const dx=snap5(x-d.x0),dy=snap5(y-d.y0),r=d.r;r.x=d.o.x+dx;r.y=d.o.y+dy;r.doors=d.o.doors.map(q=>[q[0]+dx,q[1]+dy]);for(const q of d.fu){q.f.x=q.x+dx;q.f.y=q.y+dy}for(const q of d.nd){q.n.x=q.x+dx;q.n.y=q.y+dy}}\n else if(d.k==='door'){const r=d.r,e=edgeOf(r,[x,y]),p=placeOn(r,e,[x,y]);d.d[0]=snap5(p[0]);d.d[1]=snap5(p[1]);if(e==='t'||e==='b')d.d[1]=e==='t'?r.y:r.y+r.h;else d.d[0]=e==='l'?r.x:r.x+r.w}\n else if(d.k==='resize'){const r=d.r,o=d.o,R=o.x+o.w,Bm=o.y+o.h,c=d.c;let nx=o.x,ny=o.y,nr=R,nb=Bm;const hx=c.length===2?c[1]:(c==='l'||c==='r'?c:''),vy=c.length===2?c[0]:(c==='t'||c==='b'?c:'');if(hx==='l')nx=Math.min(snap5(x),R-60);else if(hx==='r')nr=Math.max(snap5(x),o.x+60);if(vy==='t')ny=Math.min(snap5(y),Bm-50);else if(vy==='b')nb=Math.max(snap5(y),o.y+50);\n  r.x=nx;r.y=ny;r.w=nr-nx;r.h=nb-ny;r.doors=d.de.map(([e,q])=>placeOn(r,e,q))}\n else if(d.k==='paint')paintAt(x,y)\n else if(d.k==='fmove'){d.f.x=snap5(d.o.x+(x-d.x0));d.f.y=snap5(d.o.y+(y-d.y0))}\n else if(d.k==='fresize'){d.f.w=Math.max(14,snap5(x-d.f.x));d.f.h=Math.max(14,snap5(y-d.f.y))}\n else if(d.k==='add'){if(!d.r&&Math.hypot(x-d.x0,y-d.y0)<8)return;if(!d.r){d.r=newRoom();O.rooms.push(d.r)}const x1=snap5(Math.min(x,d.x0)),y1=snap5(Math.min(y,d.y0));d.r.x=x1;d.r.y=y1;d.r.w=Math.max(90,snap5(Math.abs(x-d.x0)));d.r.h=Math.max(70,snap5(Math.abs(y-d.y0)))}}\nfunction newRoom(){const n=document.getElementById('rname').value.trim()||'New Room';return{id:'room'+Date.now().toString(36),label:n,x:0,y:0,w:160,h:120,doors:[],open:false,color:PAL[O.rooms.length%PAL.length]}}\nfunction finishRoom(r){r.doors=[];ED.sel=r}\nfunction edUp(){const d=ED.drag;if(d&&d.k==='add'){if(!d.r){d.r=newRoom();d.r.x=snap5(d.x0-80);d.r.y=snap5(d.y0-60);O.rooms.push(d.r)}finishRoom(d.r);setTool('move');tmsg('Room “'+d.r.label+'” added with no door yet. Drag its sides or corners to fit, then use “+ Door” to add a door (agents can only enter through doors).')}\n else if(d&&d.k==='door')tmsg('Door moved. Drag it along any wall of its room. Save to keep it.')\n else if(d&&(d.k==='fmove'||d.k==='fresize'))tmsg((d.k==='fmove'?'Spot moved':'Spot resized')+'. Save to keep it.')\n else tmsg(d&&d.k==='paint'?'Path updated (teal = walkable).':'Updated. Save to keep it.');buildNav()}\nfunction edTap(x,y){const t=ED.tool;\n if(t==='chair'){pushUndo();O.furniture.push({k:'chair',x:snap5(x-12),y:snap5(y-12),w:24,h:24,placed:true});ED.selF=O.furniture[O.furniture.length-1];ED.sel=null;buildNav();return tmsg('Chair spot placed — agents will sit here. Drag to move, corner to resize. Save to keep it.')}\n if(t==='table'){pushUndo();O.furniture.push({k:'table',x:snap5(x-22),y:snap5(y-15),w:44,h:30,placed:true});ED.selF=O.furniture[O.furniture.length-1];ED.sel=null;buildNav();return tmsg('Table spot placed — agents will work here. Drag to move, corner to resize. Save to keep it.')}\n if(t==='toilet'){pushUndo();O.furniture.push({k:'toilet',x:snap5(x-14),y:snap5(y-17),w:28,h:34,placed:true});ED.selF=O.furniture[O.furniture.length-1];ED.sel=null;buildNav();return tmsg('Toilet spot placed — agents will visit it. Drag to move, corner to resize. Save to keep it.')}\n if(t==='waypoint'){pushUndo();O.waypoints.push({x:snap5(x),y:snap5(y)});return tmsg('Movement point added. Add more points to create an agent route.')}\n if(t==='clearpoints'){pushUndo();O.waypoints=[];return tmsg('Movement points cleared.')}\n if(t==='delroom'){const sp=spotAt(x,y);if(sp){pushUndo();O.furniture=O.furniture.filter(f=>f!==sp);ED.selF=null;buildNav();return tmsg('Spot deleted.')}const r=roomAt(x,y);if(!r)return tmsg('Tap inside a room to delete it.');pushUndo();const inR=(px,py)=>px>=r.x&&px<=r.x+r.w&&py>=r.y&&py<=r.y+r.h;O.furniture=O.furniture.filter(f=>!inR(f.x+f.w/2,f.y+f.h/2));O.rooms=O.rooms.filter(q=>q!==r);ED.sel=null;buildNav();return tmsg('“'+r.label+'” deleted with its furniture. Agent desks stay where they were. Undo brings it back.')}\n if(t==='rename'){const r=roomAt(x,y);if(!r)return tmsg('Tap a room to rename it.');const n=document.getElementById('rname').value.trim();if(!n)return tmsg('Type a name in the box first.');pushUndo();r.label=n;ED.sel=r;return tmsg('Renamed to “'+n+'”.')}\n if(t!=='door'&&t!=='undoor')return;const tol=Math.max(16,24/cam.z);\n if(t==='door'){let best=null,bd=1e9;for(const r of O.rooms){if(r.open)continue;for(const e of['t','b','l','r']){const p=placeOn(r,e,[x,y]),d=Math.hypot(x-p[0],y-p[1]);if(d<bd){bd=d;best={r,p:[snap5(p[0]),snap5(p[1])]}}}}\n  if(!best||bd>tol)return tmsg('Tap closer to a room wall to add a door.');if(best.r.doors.some(d=>Math.hypot(d[0]-best.p[0],d[1]-best.p[1])<24))return tmsg('A door is already there.');pushUndo();best.r.doors.push(best.p);buildNav();tmsg('Door added. Tap “− Door” then a door to remove it.')}\n else{let best=null,bd=1e9;for(const r of O.rooms)for(const d of r.doors){const e=Math.hypot(x-d[0],y-d[1]);if(e<bd){bd=e;best={r,d}}}if(!best||bd>tol)return tmsg('Tap a red door dot to remove it.');pushUndo();best.r.doors=best.r.doors.filter(d=>d!==best.d);buildNav();tmsg('Door removed.')}}\ndocument.querySelectorAll('#tools [data-tool]').forEach(b=>b.onclick=()=>{ED.tool=b.dataset.tool;document.querySelectorAll('#tools [data-tool]').forEach(x=>x.classList.toggle('on',x===b));\n tmsg({addroom:'Drag on empty ground to draw a new room (or tap for a default size). Set its name in the box first.',delroom:'Tap a spot or a room to delete it.',rename:'Type a name in the box, then tap a room.',pan:'Drag to move the view while editing. Outside the editor, dragging the map moves it too.',move:'Drag a room or spot to move it; drag a side or corner to reshape; drag a red door dot to slide the door along the walls.',resize:'Drag a corner to resize.',door:'Tap a room wall to add a door.',undoor:'Tap a red door dot to remove it.',paint:'Drag to mark walkable cells (sand colored).',erase:'Drag to block cells so agents avoid them.',chair:'Tap to place a chair spot (agents sit here). Only visible in the editor.',table:'Tap to place a table spot (agents work here). Only visible in the editor.',toilet:'Tap to place a toilet spot (agents visit it). Only visible in the editor.',waypoint:'Tap to add agent movement points. Agents may visit these points; guides show only in edit mode.',clearpoints:'Clear all saved movement points.'}[ED.tool])});\ndocument.getElementById('brush').onchange=e=>ED.brush=+e.target.value;\ndocument.addEventListener('keydown',e=>{if(!editMode||!ED.selF||/INPUT|TEXTAREA|SELECT/.test(document.activeElement?.tagName||''))return;if(e.key==='Delete'||e.key==='Backspace'){pushUndo();O.furniture=O.furniture.filter(f=>f!==ED.selF);ED.selF=null;buildNav();tmsg('Spot deleted.')}});\ndocument.getElementById('tUndo').onclick=()=>{const s=ED.undo.pop();if(s){applyLayout(s);tmsg('Undone.')}else tmsg('Nothing to undo.')};\nasync function saveLayout(){const s=snapshot();let where=[];try{localStorage.setItem('office-layout',s);where.push('this browser')}catch{}\n try{const r=await fetch('/api/settings/office-layout',{method:'PUT',headers:{'content-type':'application/json'},body:s});if(r.ok)where.push('the server')}catch{}\n tmsg(where.length?'Saved to '+where.join(' and ')+'.':'Could not save here. Use Export / Import to copy it.')}\ndocument.getElementById('tSave').onclick=saveLayout;\nlet rt=0;document.getElementById('tReset').onclick=()=>{if(Date.now()-rt>3000){rt=Date.now();return tmsg('Tap Reset again within 3 seconds to replace this layout with the office-floor starter.')}{pushUndo();applyLayout(DEFAULT_LAYOUT);rebuildDesks();try{localStorage.removeItem('office-layout')}catch{}tmsg('Office-floor starter loaded. Press Save to keep it on the server.')}};\nlet vt=0;document.getElementById('tVillage').onclick=()=>{if(Date.now()-vt>3000){vt=Date.now();return tmsg('Tap Classic village again within 3 seconds to load the old village layout.')}pushUndo();applyLayout(JSON.stringify({...VILLAGE_STARTER,pa:[],pd:[]}));rebuildDesks();tmsg('Classic village loaded. Press Save to keep it.')};\nfunction rebuildDesks(){for(const id of Object.keys(A))delete A[id];rebuildAgents()}\ndocument.getElementById('tIO').onclick=()=>{const t=document.getElementById('tio'),row=document.getElementById('tioRow');t.hidden=row.hidden=!t.hidden;if(!t.hidden){t.value=snapshot();tmsg('Copy this to back it up, or paste a layout and press Apply.')}};\ndocument.getElementById('tCopy').onclick=async()=>{const t=document.getElementById('tio');t.select();try{await navigator.clipboard.writeText(t.value);tmsg('Copied.')}catch{tmsg('Press and hold the text to copy it.')}};\ndocument.getElementById('tApply').onclick=()=>{try{pushUndo();applyLayout(document.getElementById('tio').value);tmsg('Layout applied. Press Save to keep it.')}catch{ED.undo.pop();tmsg('That text is not a valid layout.')}};\n(async()=>{let L=null;try{L=localStorage.getItem('office-layout')}catch{}if(L)try{applyLayout(L);rebuildDesks()}catch{}\n try{const r=await fetch('/api/settings/office-layout');if(r.ok){const j=await r.json();if(j&&j.rooms){applyLayout(j);rebuildDesks()}}}catch{}})();\ndocument.getElementById('closeSettings').onclick=()=>{showOffice();(editMode=false,document.body.classList.toggle('editing',false));document.getElementById('tools').hidden=true;document.getElementById('gear').classList.remove('on');document.getElementById('gear').textContent='⚙ SETTINGS'};\ndocument.getElementById('gear').onclick=()=>{if(document.getElementById('settings').hidden){showSettings();(editMode=false,document.body.classList.toggle('editing',false));document.getElementById('tools').hidden=true;document.getElementById('gear').classList.remove('on');document.getElementById('gear').textContent='⚙ SETTINGS'}else{showOffice();((office3d&&setView3D(false)),editMode=true,document.body.classList.toggle('editing',true));document.getElementById('tools').hidden=false;document.getElementById('gear').classList.add('on');document.getElementById('gear').textContent='✕ Close Edit';}};\n\n// Startup recovery: make sure the office canvas and default agents are visible on first load.\ntry {\n  if (!Object.values(mapState).some(Boolean)) {\n    for (const r of R) mapState[r.id] = true;\n    localStorage.setItem('agent-map-state', JSON.stringify(mapState));\n    rebuildAgents();\n  }\n  showOffice();\n  requestAnimationFrame(() => {\n    fit();\n    if (!vw || !vh) setTimeout(() => { fit(); draw(performance.now()); }, 120);\n    else draw(performance.now());\n  });\n} catch (err) { console.error('Office startup recovery failed:', err); }\n\n// ===== OFFIC8: office audio, Learning Center, Telegram, morning report =====\nconst ofEsc=s=>String(s??'').replace(/[&<>\"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c]));\nlet AGENT_DEFAULTS={},AUDIO_EVENTS=['greet','received','done','attention','goodbye'],AUDIO_LABELS={greet:'Greeting',received:'Task received',done:'Task done',attention:'Needs approval / problem',goodbye:'Goodbye'};\nfetch('/api/agent-defaults').then(r=>r.json()).then(d=>{AGENT_DEFAULTS=d.agents||{};if(d.eventLabels)AUDIO_LABELS=d.eventLabels;const p=document.getElementById('st-agents');if(p&&!p.hidden)renderAgentBios()}).catch(()=>{});\nconst OfficeAudio=(()=>{\n const KEY='offic8-audio';let cfg={muted:false,volume:0.8,events:{greet:true,received:true,done:true,attention:true,goodbye:true},ver:{}};\n try{const s=JSON.parse(localStorage.getItem(KEY)||'{}');cfg={...cfg,...s,events:{...cfg.events,...(s.events||{})},ver:s.ver||{}}}catch{}\n let unlocked=false,pending=null,cur=null;const missing=new Set(),last={};\n const unlock=()=>{if(unlocked)return;unlocked=true;if(pending){const p=pending;pending=null;play(p[0],p[1])}};\n ['pointerdown','keydown','touchstart'].forEach(e=>addEventListener(e,unlock,{once:true,capture:true}));\n const src=(agent,ev)=>'/api/audio/'+encodeURIComponent(agent)+'/'+ev+(cfg.ver[agent]?'?v='+cfg.ver[agent]:'');\n function play(agent,ev){if(!agent||cfg.muted||cfg.events[ev]===false)return;const k=agent+'/'+ev;if(missing.has(k))return;const now=Date.now();if(last[k]&&now-last[k]<4000)return;last[k]=now;\n  if(!unlocked){pending=[agent,ev];return}\n  try{if(cur)cur.pause();const a=new Audio(src(agent,ev));a.volume=cfg.volume;a.onerror=()=>missing.add(k);cur=a;a.play().catch(()=>{})}catch{}}\n return {play,cfg,save(){localStorage.setItem(KEY,JSON.stringify(cfg))},bump(agent){cfg.ver[agent]=Date.now();for(const k of [...missing])if(k.startsWith(agent+'/'))missing.delete(k);this.save()},preview(agent,ev){const a=new Audio(src(agent,ev));a.volume=cfg.volume;return a.play()}};\n})();\nasync function ofGenerateClips(agentId,statusEl){const st=statusEl||{set textContent(v){}};st.textContent='Generating 5 clips… (about 20–40 seconds)';try{const r=await fetch('/api/audio/'+encodeURIComponent(agentId)+'/generate',{method:'POST',headers:{'content-type':'application/json'},body:'{}'});const d=await r.json().catch(()=>({}));if(r.status===401)throw Error('Sign in under API Management first.');if(!r.ok&&!d.done)throw Error(d.error||'Generation failed');OfficeAudio.bump(agentId);st.textContent=(d.done||[]).length+' of 5 clips ready'+(d.failed?.length?' · failed: '+d.failed.map(f=>f.event+' ('+f.error+')').join(', '):' ✓');return d}catch(e){st.textContent='⚠ '+e.message;return null}}\nasync function renderOfficeAudioCard(){const box=document.getElementById('officeAudioCard');if(!box)return;const c=OfficeAudio.cfg;let have={};try{have=(await (await fetch('/api/audio')).json()).have||{}}catch{}\n box.innerHTML='<h2>🔊 Office audio</h2><p>Each agent has 5 short voice clips, made once with your speech model in the agent\\'s own Gemini voice and stored in R2. They play when you open an agent, when it receives and finishes a task, when it needs you, and when you close its panel. Edit an agent\\'s lines in its bio card below, then regenerate its clips. Browsers only allow sound after your first tap on the page.</p>'\n +'<div class=\"lc-row\"><label><input type=\"checkbox\" id=\"oaMute\" '+(c.muted?'checked':'')+'> Mute all</label><label>Volume <input type=\"range\" id=\"oaVol\" min=\"0\" max=\"1\" step=\"0.05\" value=\"'+c.volume+'\"></label></div>'\n +'<div class=\"lc-row\">'+AUDIO_EVENTS.map(e=>'<label><input type=\"checkbox\" data-oaev=\"'+e+'\" '+(c.events[e]!==false?'checked':'')+'> '+ofEsc(AUDIO_LABELS[e]||e)+'</label>').join('')+'</div>'\n +'<div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Agent</th>'+AUDIO_EVENTS.map(e=>'<th>'+ofEsc((AUDIO_LABELS[e]||e).split(' (')[0])+'</th>').join('')+'</tr></thead><tbody>'+R.filter(r=>!r.inactive).map(r=>'<tr><td><b>'+ofEsc(r.name)+'</b></td>'+AUDIO_EVENTS.map(e=>'<td>'+((have[r.id]||[]).includes(e)?'<button class=\"oa-play\" data-a=\"'+r.id+'\" data-e=\"'+e+'\">▶</button>':'<small style=\"opacity:.5\">—</small>')+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>'\n +'<div class=\"agent-actions\"><button class=\"primary\" id=\"oaGenAll\">Generate clips for all agents</button></div><div class=\"api-status\" id=\"oaStatus\"></div>';\n box.querySelector('#oaMute').onchange=e=>{c.muted=e.target.checked;OfficeAudio.save()};box.querySelector('#oaVol').oninput=e=>{c.volume=+e.target.value;OfficeAudio.save()};\n box.querySelectorAll('[data-oaev]').forEach(i=>i.onchange=()=>{c.events[i.dataset.oaev]=i.checked;OfficeAudio.save()});\n box.querySelectorAll('.oa-play').forEach(b=>b.onclick=()=>OfficeAudio.preview(b.dataset.a,b.dataset.e).catch(()=>alert('Could not play this clip.')));\n box.querySelector('#oaGenAll').onclick=async ev=>{const btn=ev.target,st=box.querySelector('#oaStatus');btn.disabled=true;const list=R.filter(r=>!r.inactive);for(let i=0;i<list.length;i++){const s={set textContent(v){st.textContent=(i+1)+'/'+list.length+' · '+list[i].name+': '+v}};const d=await ofGenerateClips(list[i].id,s);if(!d&&/Sign in/.test(st.textContent))break}btn.disabled=false;renderOfficeAudioCard()};\n}\n// ---- Learning Center ----\nconst LC={state:null,filter:{agent:'',status:'accepted'},\n async load(){const root=document.getElementById('lcRoot');if(!root)return;root.innerHTML='Loading…';try{this.state=await apiReq('/api/learning');this.render()}catch(e){root.innerHTML='<p class=\"api-status\">⚠ '+ofEsc(e.message)+'</p>'}},\n render(){const s=this.state,st=s.settings,root=document.getElementById('lcRoot');const badge=(ok,t)=>'<span class=\"api-badge '+(ok?'ok':'bad')+'\">'+(ok?'✓ ':'✗ ')+t+'</span>';\n  root.innerHTML='<div class=\"lc-row\">'+badge(st.enabled,'Night study '+(st.enabled?'on':'off'))+badge(s.tavily,'Tavily web search')+badge(s.telegram,'Telegram bot')+'</div><p class=\"api-hint\">'+ofEsc(s.schedule)+' Each run, one agent searches the web on one of its focus topics, writes a lesson, and two judges review it (normally Analyst for accuracy and Inspector for quality; Secretary replaces whichever judge is the learner). Approved lessons go into that agent\\'s instructions. Levels: LOW until 10 approved lessons, MEDIUM until 30, then HIGH.'+(s.tavily?'':' <b>Night study needs the TAVILY_API_KEY secret on the offic8 Worker.</b>')+'</p>'\n  +'<section class=\"api-category\"><h3>⚙ Settings</h3><div class=\"lc-row\"><label><input type=\"checkbox\" id=\"lcEnabled\" '+(st.enabled?'checked':'')+'> Night study on (12–5 AM PH)</label><label>Lessons per 15-min run <select id=\"lcCycles\"><option '+(st.cyclesPerRun==1?'selected':'')+'>1</option><option '+(st.cyclesPerRun==2?'selected':'')+'>2</option></select></label><label><input type=\"checkbox\" id=\"lcTg\" '+(st.telegramReport?'checked':'')+'> Send morning report to Telegram</label><label>Curriculum steps per night <select id=\"lcCur\">'+[0,3,6,10].map(n=>'<option '+((st.curriculumPerNight??6)==n?'selected':'')+'>'+n+'</option>').join('')+'</select></label></div><p class=\"api-hint\">1 lesson per run = about 20 lessons a night (2–3 per agent), using roughly 60–80 chat requests. Use 2 only if your free model limits allow it.</p>'\n  +'<label class=\"settings-field\"><span>🎨 Hub Brand Guide: every agent follows this in public and client work (name, tone, colours, words to use or avoid, hashtags, contact details)</span><textarea id=\"lcBrand\" placeholder=\"e.g. Brand: ANZ & Co. · Tone: friendly, professional, Taglish OK on social · Colours: pink #e91e63 and purple #7b1fa2 · Always include: Santo Tomas, Batangas · Never: slang, prices without VAT note\">'+ofEsc(st.brandGuide||'')+'</textarea></label><div class=\"agent-actions\"><button class=\"primary\" id=\"lcSave\">Save settings</button></div><div class=\"api-status\" id=\"lcStatus\"></div></section>'\n  +'<section class=\"api-category\"><h3>🧑‍🎓 Agents</h3><div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Agent</th><th>Level</th><th>Approved</th><th>Rejected</th><th>Waiting</th><th>Judges</th><th>Extra focus topics (one per line, studied first)</th><th></th></tr></thead><tbody>'\n  +s.agents.map(a=>'<tr><td><b>'+ofEsc(a.name)+'</b><br><small style=\"opacity:.65\">'+ofEsc(a.defaultFocus.slice(0,3).join(' · '))+'</small></td><td><span class=\"lc-level lc-'+a.level+'\">'+a.level+'</span></td><td>'+a.accepted+'</td><td>'+a.rejected+'</td><td>'+a.pending+'</td><td><small>'+a.judges.map(j=>ofEsc((R.find(r=>r.id===j)||{}).name||j)).join(' + ')+'</small></td><td><textarea data-focus=\"'+a.id+'\" rows=\"2\" style=\"min-width:180px;width:100%\">'+ofEsc(st.focus?.[a.id]||'')+'</textarea></td><td><button data-study=\"'+a.id+'\">Study now</button></td></tr>').join('')\n  +'</tbody></table></div><div class=\"api-status\" id=\"lcRunStatus\"></div></section>'\n  +'<section class=\"api-category\"><h3>☀ Morning report</h3><p class=\"api-hint\">The Secretary writes it at 5 AM from the night\\'s results and shows it the first time you open OFFIC8 that day.</p><div class=\"agent-actions\"><button id=\"lcShowReport\">Show latest report</button><button id=\"lcRewrite\">Rewrite report now</button></div><div class=\"api-status\" id=\"lcRepStatus\"></div></section>'\n  +'<section class=\"api-category\"><h3>📚 Knowledge library</h3><div class=\"lc-row\"><select id=\"lcFAgent\"><option value=\"\">All agents</option>'+s.agents.map(a=>'<option value=\"'+a.id+'\" '+(this.filter.agent===a.id?'selected':'')+'>'+ofEsc(a.name)+'</option>').join('')+'</select><select id=\"lcFStatus\">'+[['accepted','Approved'],['pending','Waiting for review'],['rejected','Rejected'],['discarded','Discarded'],['','All']].map(([v,l])=>'<option value=\"'+v+'\" '+(this.filter.status===v?'selected':'')+'>'+l+'</option>').join('')+'</select></div><div id=\"lcItems\">Loading…</div></section>'\n  +'<section class=\"api-category\"><h3>🕘 Recent activity</h3>'+(s.log.length?s.log.map(l=>'<div class=\"lc-log\"><b>'+ofEsc((R.find(r=>r.id===l.agent_id)||{}).name||l.agent_id)+'</b> · '+ofEsc(l.outcome)+' · '+ofEsc(l.topic||'')+'<br><small>'+ofEsc(new Date(l.created_at).toLocaleString())+' — '+ofEsc(l.detail||'')+'</small></div>').join(''):'<p class=\"api-hint\">No study runs yet.</p>')+'</section>';\n  const q=id=>root.querySelector(id);\n  q('#lcSave').onclick=async()=>{const focus={};root.querySelectorAll('[data-focus]').forEach(t=>focus[t.dataset.focus]=t.value);q('#lcStatus').textContent='Saving…';try{await apiReq('/api/learning/settings',{method:'PUT',body:JSON.stringify({enabled:q('#lcEnabled').checked,cyclesPerRun:+q('#lcCycles').value,telegramReport:q('#lcTg').checked,curriculumPerNight:+q('#lcCur').value,brandGuide:q('#lcBrand').value,focus})});q('#lcStatus').textContent='Saved ✓'}catch(e){q('#lcStatus').textContent='⚠ '+e.message+(/sign-in/i.test(e.message)?' (sign in under API Management)':'')}};\n  root.querySelectorAll('[data-study]').forEach(b=>b.onclick=async()=>{const id=b.dataset.study,st=q('#lcRunStatus');b.disabled=true;st.textContent='📖 '+((R.find(r=>r.id===id)||{}).name||id)+' is studying (search → lesson → 2 reviews)… up to a minute.';try{const focus=root.querySelector('[data-focus=\"'+id+'\"]').value.split('\\n').map(x=>x.trim()).filter(Boolean);const d=await apiReq('/api/learning/run',{method:'POST',body:JSON.stringify({agent:id,topic:focus[0]||undefined})});st.innerHTML=d.ok?'<b>'+ofEsc(d.status.toUpperCase())+'</b>: “'+ofEsc(d.title)+'” ('+ofEsc(d.level)+') — '+d.reviews.map(r=>ofEsc((R.find(x=>x.id===r.judge)||{}).name||r.judge)+': '+ofEsc(r.verdict)+(r.score!=null?' '+r.score+'/10':'')+' — '+ofEsc(r.note)).join(' · '):'⚠ '+ofEsc(d.error||d.outcome);this.load()}catch(e){st.textContent='⚠ '+e.message}finally{b.disabled=false}});\n  q('#lcShowReport').onclick=()=>ofShowReport(true);\n  q('#lcRewrite').onclick=async()=>{q('#lcRepStatus').textContent='The Secretary is writing…';try{await apiReq('/api/learning/report',{method:'POST'});q('#lcRepStatus').textContent='Done ✓';ofShowReport(true)}catch(e){q('#lcRepStatus').textContent='⚠ '+e.message}};\n  q('#lcFAgent').onchange=e=>{this.filter.agent=e.target.value;this.items()};q('#lcFStatus').onchange=e=>{this.filter.status=e.target.value;this.items()};\n  this.items()},\n async items(){const box=document.getElementById('lcItems');if(!box)return;box.textContent='Loading…';try{const p=new URLSearchParams();if(this.filter.agent)p.set('agent',this.filter.agent);if(this.filter.status)p.set('status',this.filter.status);const d=await apiReq('/api/learning/knowledge?'+p);\n  box.innerHTML=d.items.length?d.items.map(k=>'<div class=\"api-entry lc-item\"><div class=\"api-entry-head\"><div><b>'+ofEsc(k.title)+'</b><br><small>'+ofEsc((R.find(r=>r.id===k.agent_id)||{}).name||k.agent_id)+' · <span class=\"lc-level lc-'+ofEsc(k.level)+'\">'+ofEsc(k.level)+'</span> · '+ofEsc(k.topic||'')+' · '+ofEsc(new Date(k.created_at).toLocaleDateString())+'</small></div><span class=\"api-badge '+(k.status==='accepted'?'ok':k.status==='rejected'||k.status==='discarded'?'bad':'')+'\">'+ofEsc(k.status)+'</span></div><p>'+ofEsc(k.summary)+'</p><details><summary>Lesson, sources and reviews</summary><pre class=\"lc-pre\">'+ofEsc(k.content)+'</pre><p><b>Sources:</b><br>'+k.sources.map(x=>'<a href=\"'+ofEsc(x.url)+'\" target=\"_blank\" rel=\"noopener noreferrer\">'+ofEsc(x.title||x.url)+'</a>').join('<br>')+'</p><p><b>Reviews:</b><br>'+k.reviews.map(r=>ofEsc((R.find(x=>x.id===r.judge)||{}).name||r.judge)+': '+ofEsc(r.verdict)+(r.score!=null?' ('+r.score+'/10)':'')+' — '+ofEsc(r.note)).join('<br>')+'</p></details><div class=\"agent-actions\">'+(k.status!=='accepted'?'<button data-kapprove=\"'+k.id+'\">✓ Approve</button>':'')+(k.status!=='discarded'?'<button data-kdiscard=\"'+k.id+'\">🗑 Discard</button>':'')+'</div></div>').join(''):'<p class=\"api-hint\">Nothing here yet.</p>';\n  box.querySelectorAll('[data-kapprove],[data-kdiscard]').forEach(b=>b.onclick=async()=>{const id=b.dataset.kapprove||b.dataset.kdiscard,act=b.dataset.kapprove?'approve':'discard';b.disabled=true;try{await apiReq('/api/learning/knowledge/'+encodeURIComponent(id)+'/'+act,{method:'POST'});this.load()}catch(e){alert(e.message)}})}catch(e){box.textContent='⚠ '+e.message}}\n};\n// ---- Skill library, curriculum and approvals (Learning Center phase 1) ----\nconst agName=id=>((typeof R!=='undefined'&&R.find(r=>r.id===id))||{}).name||id;\nfunction ofModal(title,html){let m=document.getElementById('ofModal');if(!m){m=document.createElement('div');m.id='ofModal';document.body.append(m)}\n m.innerHTML='<div class=\"of-modal\"><div class=\"of-modal-head\"><h3>'+ofEsc(title)+'</h3><button type=\"button\" data-close>✕</button></div>'+html+'</div>';m.hidden=false;\n m.querySelector('[data-close]').onclick=()=>m.hidden=true;m.onclick=e=>{if(e.target===m)m.hidden=true};return m}\nconst SKL={async load(){const box=document.getElementById('skLibRoot');if(!box)return;box.textContent='Loading…';try{const d=await apiReq('/api/skills');\n box.innerHTML='<p class=\"api-hint\">Skills live in GitHub (<code>learning/</code>) and reach the agents on each deploy. Agents see their skill list in every chat and open one with <b>read_skill</b>. Every agent also reads the <a href=\"/learning/hub-brand-guide.md\" target=\"_blank\" rel=\"noopener\">Hub Brand Guide</a>. '+ofEsc(d.expertDecision||'')+'</p>'\n +'<div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Agent</th><th>Responsibility</th><th>Skills</th></tr></thead><tbody>'+Object.entries(d.assignments||{}).map(([a,ids])=>'<tr><td><b>'+ofEsc(agName(a))+'</b></td><td><small>'+ofEsc(d.roles?.[a]||'')+'</small></td><td><small>'+ids.map(ofEsc).join(', ')+'</small></td></tr>').join('')+'</tbody></table></div>'\n +'<div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Skill</th><th>What it is for</th><th>Source &amp; license</th><th>Agents</th></tr></thead><tbody>'+d.skills.map(s=>'<tr><td><a href=\"/learning/'+ofEsc(s.path)+'\" target=\"_blank\" rel=\"noopener\"><b>'+ofEsc(s.id)+'</b></a></td><td><small>'+ofEsc(s.description||s.title)+'</small></td><td><small>'+(s.origin==='installed'?'<a href=\"'+ofEsc(s.source)+'\" target=\"_blank\" rel=\"noopener noreferrer\">'+ofEsc(s.repo)+'@'+ofEsc(String(s.commit).slice(0,7))+'</a><br><span class=\"api-badge ok\">'+ofEsc(s.license)+'</span>':'<span class=\"api-badge\">OFFIC8</span>')+'</small></td><td><small>'+s.agents.map(agName).map(ofEsc).join(', ')+'</small></td></tr>').join('')+'</tbody></table></div>'\n +'<p class=\"api-hint\"><a href=\"/learning/ASSIGNMENTS.md\" target=\"_blank\" rel=\"noopener\">Assignment table</a> · <a href=\"/learning/EXCLUDED.md\" target=\"_blank\" rel=\"noopener\">Skills not installed and why</a></p>'}catch(e){box.textContent='⚠ '+e.message}}};\nconst CUR={async load(){const box=document.getElementById('curRoot');if(!box)return;box.textContent='Loading…';try{const d=await apiReq('/api/learning/curriculum');this.render(d)}catch(e){box.textContent='⚠ '+e.message}},\n render(d){const box=document.getElementById('curRoot');const LV=['LOW','MEDIUM','HIGH'],NM={LOW:'Beginner',MEDIUM:'Intermediate',HIGH:'Advanced'};\n  const mark=s=>!s?'<span class=\"api-badge\">–</span>':s.status==='done'||s.status==='passed'?'<span class=\"api-badge ok\">✓'+(s.score!=null?' '+s.score:'')+'</span>':'<span class=\"api-badge bad\">✗'+(s.score!=null?' '+s.score:'')+'</span>';\n  box.innerHTML='<p class=\"api-hint\">Each level has a lesson, an exercise (the Inspector grades it against the pass criteria) and a knowledge check (graded automatically, 75% to pass; the answer key never goes to the agent). Passing all three unlocks the next level, and the agent\\'s passed key points join its instructions. ▶ Train runs the steps one after another (lesson → exercise → check), retries once with the Inspector\\'s notes, and stops when a level is passed or a step fails twice. At night the agents also train by themselves (see Night study settings below). Needs admin sign-in; each step uses a few model requests.</p><div class=\"agent-actions\"><button class=\"primary\" id=\"curTrainAll\">▶ Train all agents</button><button id=\"curStop\" hidden>■ Stop</button></div>'\n  +'<div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Agent</th>'+LV.map(l=>'<th>'+l+' — '+NM[l]+'<br><small>lesson · exercise · check</small></th>').join('')+'<th>Next step</th></tr></thead><tbody>'\n  +d.agents.map(a=>{const cur=a.current;const L=cur?a.levels[cur]:null;const next=!cur?'':(!L.lesson||L.lesson.status!=='done')?'lesson':(L.exercise?.status!=='passed')?'exercise':'check';\n   return '<tr><td><b>'+ofEsc(a.name)+'</b><br><small style=\"opacity:.7\">'+ofEsc(a.role)+'</small></td>'+LV.map(l=>{const s=a.levels[l];return '<td'+(s.complete?' style=\"background:rgba(29,122,76,.08)\"':'')+'><a href=\"#\" data-view=\"'+a.id+'|'+l+'\"><small>'+ofEsc(a.titles[l]||'')+'</small></a><br>'+mark(s.lesson)+' '+mark(s.exercise)+' '+mark(s.check)+(s.exercise?.feedback||s.check?.feedback?' <a href=\"#\" data-res=\"'+a.id+'|'+l+'\"><small>results</small></a>':'')+'</td>'}).join('')\n   +'<td>'+(cur?'<button class=\"primary\" data-train=\"'+a.id+'\">▶ Train</button> <button data-step=\"'+a.id+'|'+cur+'|'+next+'\" title=\"Run only the next step\">'+({lesson:'📖 ',exercise:'🛠 ',check:'📝 '})[next]+'1 step</button>':'<span class=\"api-badge ok\">All levels complete</span>')+'</td></tr>'}).join('')+'</tbody></table></div><div class=\"api-status\" id=\"curStatus\"></div>';\n  const st=box.querySelector('#curStatus');\n  const log=m=>{const s=box.querySelector('#curStatus');if(s)s.innerHTML=m};\n  const train=async id=>{let fails=0,lastKey='';for(let n=0;n<12&&!this.stop;n++){log('⏳ '+ofEsc(agName(id))+': working on the next step… (up to a minute)');let r;try{r=await apiReq('/api/learning/curriculum/'+id+'/next',{method:'POST'})}catch(e){log('⚠ '+ofEsc(e.message)+(/sign-in/i.test(e.message)?' (sign in under API Management)':''));return false}\n    if(r.done){log('🎓 '+ofEsc(agName(id))+' has finished every level.');return true}if(!r.ok){log('⚠ '+ofEsc(agName(id))+': '+ofEsc(r.error||'failed'));return false}\n    const key=r.level+r.step;fails=r.status==='failed'?(key===lastKey?fails+1:1):0;lastKey=key;\n    log((r.status==='failed'?'✗ ':'✓ ')+ofEsc(agName(id))+' · '+r.level+' '+r.step+': '+ofEsc(r.status)+(r.score!=null?' ('+r.score+')':'')+(r.feedback?.missed?.length?' — missed: '+ofEsc(r.feedback.missed.join('; ')):''));\n    if(fails>=2){log('✗ '+ofEsc(agName(id))+' failed '+r.level+' '+r.step+' twice; open “results” to see why.');return false}\n    if(r.step==='check'&&r.status==='passed'){log('🎉 '+ofEsc(agName(id))+' passed '+r.level+'!');return true}}return false};\n  box.querySelectorAll('[data-train]').forEach(b=>b.onclick=async()=>{const id=b.dataset.train;this.stop=false;b.disabled=true;await train(id);const msg=box.querySelector('#curStatus')?.innerHTML;await this.load();log(msg)});\n  const all=box.querySelector('#curTrainAll'),stop=box.querySelector('#curStop');\n  if(stop)stop.onclick=()=>{this.stop=true;stop.disabled=true};\n  if(all)all.onclick=async()=>{this.stop=false;all.disabled=true;stop.hidden=false;const lines=[];for(const a of d.agents.filter(x=>x.current)){if(this.stop)break;await train(a.id);lines.push(box.querySelector('#curStatus')?.innerHTML||'')}await this.load();log(lines.join('<br>')||'Nothing to train.')};\n box.querySelectorAll('[data-step]').forEach(b=>b.onclick=async()=>{const [id,lv,step]=b.dataset.step.split('|');b.disabled=true;st.textContent='⏳ '+agName(id)+': '+step+' ('+lv+')… this can take up to a minute.';\n   try{const r=await apiReq('/api/learning/curriculum/'+id+'/'+lv+'/'+step,{method:'POST'});if(!r.ok)throw Error(r.error||'Failed');\n    st.innerHTML='<b>'+ofEsc(agName(id))+' · '+lv+' '+step+': '+ofEsc(String(r.status).toUpperCase())+'</b>'+(r.score!=null?' — score '+r.score+(r.total?' ('+r.right+'/'+r.total+' correct)':'/10'):'')+(r.feedback?.feedback?'<br>'+ofEsc(r.feedback.feedback):'')+(r.output&&step==='lesson'?'<pre class=\"lc-pre\">'+ofEsc(r.output)+'</pre>':'');this.load().then(()=>{const s2=document.getElementById('curStatus');if(s2)s2.innerHTML=st.innerHTML})}\n   catch(e){st.textContent='⚠ '+e.message+(/sign-in/i.test(e.message)?' (sign in under API Management)':'');b.disabled=false}});\n  box.querySelectorAll('[data-view]').forEach(x=>x.onclick=async e=>{e.preventDefault();const [id,lv]=x.dataset.view.split('|');try{const L=await apiReq('/api/learning/lesson/'+id+'/'+lv);ofModal(agName(id)+' · '+lv+' — '+L.title,'<h4>Lesson</h4><div class=\"lc-pre\">'+ofEsc(L.lesson)+'</div><h4>Key points</h4><div class=\"lc-pre\">'+ofEsc(L.keyPoints)+'</div><h4>Exercise</h4><div class=\"lc-pre\">'+ofEsc(L.exercise)+'</div><h4>Pass criteria</h4><div class=\"lc-pre\">'+ofEsc(L.criteria)+'</div><p class=\"api-hint\">Knowledge check: '+L.questions+' questions (answers are kept on the server).</p>')}catch(err){alert(err.message)}});\n  box.querySelectorAll('[data-res]').forEach(x=>x.onclick=e=>{e.preventDefault();const [id,lv]=x.dataset.res.split('|');const s=d.agents.find(a=>a.id===id).levels[lv];const ex=s.exercise?.feedback,ck=s.check?.feedback;\n   ofModal(agName(id)+' · '+lv+' results',(ex?'<h4>Exercise — '+ofEsc(ex.verdict||s.exercise.status)+' '+(ex.score??'')+'/10</h4><p>'+ofEsc(ex.feedback||'')+'</p>'+(ex.missed?.length?'<p><b>Missed:</b> '+ex.missed.map(ofEsc).join('; ')+'</p>':''):'')+(ck?'<h4>Knowledge check — '+ck.right+'/'+ck.total+'</h4>'+(ck.detail||[]).map(q=>'<div>'+(q.correct?'✅':'❌')+' '+ofEsc(q.question)+'<br><small>Answered: '+ofEsc(q.chosen||'—')+'</small></div>').join(''):''))})}};\nconst APV={filter:'awaiting_approval',\n async pages(){const el=document.getElementById('apvPages');el.textContent='Loading your Pages…';\n  try{const d=await apiReq('/api/content/fb-pages?refresh=1');if(!d.pages){el.innerHTML='<p class=\"api-hint\">'+ofEsc(d.note||'Sign in under API Management first.')+'</p>';return}\n   if(!d.pages.length){el.innerHTML='<p class=\"api-hint\">⚠ '+ofEsc(d.error||'Facebook returned no Pages for this login.')+'</p>';return}\n   el.innerHTML=d.pages.map(p=>'<label class=\"rp-row\"><input type=\"checkbox\" value=\"'+ofEsc(p.id)+'\"'+(p.enabled?' checked':'')+(p.main||!p.can_post?' disabled':'')+'> '+ofEsc(p.name)+(p.main?' <small>(main Page)</small>':'')+(!p.can_post?' <small>(no posting permission)</small>':'')+'</label>').join('')+(d.error?'<p class=\"api-hint\">⚠ '+ofEsc(d.error)+'</p>':'')+'<p class=\"api-hint\">A Page missing here? Make a new token in your Meta app, tick that Page too, and save it as FACEBOOK_AUTOMATION_PAGE_TOKEN.</p><div class=\"agent-actions\"><button class=\"primary\" id=\"apvPagesSave\">Save Pages</button><span id=\"apvPagesSt\" class=\"api-status\"></span></div>';\n   el.querySelector('#apvPagesSave').onclick=async()=>{const ids=[...el.querySelectorAll('input:checked:not(:disabled)')].map(x=>x.value);const st=el.querySelector('#apvPagesSt');try{await apiReq('/api/content/fb-pages',{method:'PUT',body:JSON.stringify({pages:ids})});st.textContent='Saved ✓ The agents can use '+(ids.length+1)+' Page'+(ids.length?'s':'')+' now.'}catch(e){st.textContent='⚠ '+e.message}}}\n  catch(e){el.innerHTML='<p class=\"api-hint\">⚠ '+ofEsc(e.message)+(/sign-in/i.test(e.message)?' (sign in under API Management)':'')+'</p>'}},\n repost(btn){const c=(this.items||[]).find(x=>x.id===btn.dataset.repost);if(!c)return;const pr=c.publish_result||{};const src=pr.pages.find(x=>x.ok&&x.id&&x.type!=='video');\n  const targets=(this.fb?.pages||[]).filter(p=>p.can_post!==false&&p.id!==src.page_id);\n  const box=document.createElement('div');box.className='api-entry';\n  if(!targets.length){box.innerHTML='<p class=\"api-hint\">No other Pages are switched on yet. Open <b>Facebook permissions for the agents</b> above, press <b>Show my Pages</b> and tick the Pages to use.</p>';btn.replaceWith(box);return}\n  box.innerHTML='<b>♻ Repost “'+ofEsc(c.title)+'”</b><p class=\"api-hint\">The Social Media Studio writes fresh copy for each Page (same facts, new hook and voice). Each one comes back here for your approval.</p>'+targets.map(p=>'<label class=\"rp-row\"><input type=\"checkbox\" value=\"'+ofEsc(p.id)+'\" checked> '+ofEsc(p.name)+'</label>').join('')+'<input class=\"rp-focus\" maxlength=\"300\" placeholder=\"Note for the copywriter (optional, e.g. friendlier tone, mention free delivery)\"><div class=\"agent-actions\"><button class=\"primary\">Write & submit</button><span class=\"api-status\"></span></div>';\n  btn.replaceWith(box);\n  box.querySelector('button').onclick=async e=>{const go=e.target,st=box.querySelector('.api-status'),pick=[...box.querySelectorAll('input:checked')].map(x=>targets.find(p=>p.id===x.value)).filter(Boolean);if(!pick.length){st.textContent='Pick at least one Page.';return}\n   go.disabled=true;st.textContent='The Social Media Studio is writing… (about a minute)';\n   const note=box.querySelector('.rp-focus').value.trim();\n   try{const r=await apiReq('/api/inbox',{method:'POST',body:JSON.stringify({agent:'social',title:'Repost to '+pick.map(p=>p.name).join(', '),instructions:'Repost our published Facebook post '+src.id+' (from '+src.page+') to these Pages: '+pick.map(p=>p.name+' (ID '+p.id+')').join(', ')+'. Copywriting: write fresh copy for EACH Page (new first line, that Page\\'s voice and 0-3 fitting hashtags; keep every fact, price and date exactly as in the original; invent nothing). Use copy_facebook_post with post_id '+src.id+' and variants (one per Page), staggered at least an hour apart with scheduled_for if posting several. Then list the captions you wrote.'+(note?' Owner note: '+note:'')})});\n    st.textContent=r.ok===false?'⚠ '+(r.error||'Could not start.'):'✓ Done — the new versions are in Waiting for you.';setTimeout(()=>{this.filter='awaiting_approval';this.load()},2500)}\n   catch(err){st.textContent='⚠ '+err.message;go.disabled=false}}},async load(){const box=document.getElementById('apvRoot');if(!box)return;box.textContent='Loading…';try{const [d,fb,ap,cs]=await Promise.all([apiReq('/api/content'+(this.filter?'?status='+this.filter:'')),apiReq('/api/content/facebook').catch(()=>null),apiReq('/api/content/autopublish').catch(()=>({pages:[]})),apiReq('/api/content/copy-sources').catch(()=>({pages:[]}))]);this.lists={ap:ap.pages.map(x=>x.id||x),cs:cs.pages};this.render(d,fb)}catch(e){box.textContent='⚠ '+e.message}},\n render(d,fb){const box=document.getElementById('apvRoot');const ST={inspecting:'Inspector checking',inspection_error:'Inspector error',changes_requested:'Changes requested',awaiting_approval:'Waiting for you',approved:'Approved — ready to publish',rejected:'Rejected',published:'Published'};\n  box.innerHTML='<p class=\"api-hint\"><b>Agent creates → Inspector checks → Secretary prepares the request → you approve → you publish.</b> Agents cannot approve or publish; the server refuses to publish anything you have not approved. Publishing: websites go to <code>/sites/…</code> on this domain; Facebook '+(fb?.connected?'<span class=\"api-badge ok\">connected: '+ofEsc((fb.pages&&fb.pages.length?fb.pages.map(x=>x.name):[fb.page?.name||fb.page?.id]).join(', '))+'</span>':d.publishing.facebook?'<span class=\"api-badge bad\">set up, but Facebook says: '+ofEsc(fb?.error||'unknown error')+'</span>':'<span class=\"api-badge\">not connected</span> (add the <code>FACEBOOK_PAGE_ID</code> and <code>FACEBOOK_PAGE_TOKEN</code> secrets to the offic8 Worker)')+'; Instagram and TikTok: post them yourself, then press <b>Mark as posted</b>. Approval requests also arrive on Telegram with Approve / Reject buttons.</p>'\n  +'<details><summary>Facebook permissions for the agents</summary><div class=\"settings-field\"><span><b>Pages OFFIC8 may post to</b> — every Page your Facebook login manages; tick the ones the agents may use (the main Page is always on).</span><div id=\"apvPages\"><button id=\"apvPagesLoad\">Show my Pages</button></div></div><label class=\"settings-field\"><span>Full authority: they post here right after the checks, without asking you (Page IDs, comma-separated)</span><input id=\"apvAuto\" value=\"'+ofEsc((this.lists?.ap||[]).join(', '))+'\"></label><label class=\"settings-field\"><span>Copy sources: pages you have the rights to, so they may copy posts from them (Page IDs, comma-separated; our own Pages are always allowed)</span><input id=\"apvCopy\" value=\"'+ofEsc((this.lists?.cs||[]).join(', '))+'\"></label><div class=\"agent-actions\"><button id=\"apvListsSave\">Save</button></div></details>'+'<div class=\"lc-row\"><select id=\"apvFilter\">'+[['awaiting_approval','Waiting for you'],['approved','Approved'],['published','Published'],['changes_requested','Changes requested'],['rejected','Rejected'],['','All']].map(([v,l])=>'<option value=\"'+v+'\" '+(this.filter===v?'selected':'')+'>'+l+'</option>').join('')+'</select><button id=\"apvRefresh\">Refresh</button></div>'\n  +(d.items.length?d.items.map(c=>{const ins=c.inspection||{};const pr=c.publish_result||{};\n   return '<div class=\"api-entry lc-item\"><div class=\"api-entry-head\"><div><b>'+ofEsc(c.title)+'</b><br><small>'+ofEsc(agName(c.agent_id))+' · '+ofEsc(c.kind)+' · '+ofEsc(c.platform)+(c.extra?.page_names?' → '+c.extra.page_names.map(ofEsc).join(', '):'')+(c.extra?.series?' · '+ofEsc(c.extra.series):'')+(c.scheduled_for?' · planned '+ofEsc(c.scheduled_for):'')+' · '+ofEsc(new Date(c.created_at).toLocaleString())+'</small></div><span class=\"api-badge '+(c.status==='published'||c.status==='approved'?'ok':c.status==='awaiting_approval'?'':'bad')+'\">'+ofEsc(ST[c.status]||c.status)+'</span></div>'\n   +(c.approval_request?'<details open><summary>Secretary\\'s approval request</summary><div class=\"lc-pre\">'+ofEsc(c.approval_request)+'</div></details>':'')\n   +'<details><summary>Inspector: '+ofEsc(ins.verdict||'—')+(ins.score!=null?' '+ins.score+'/10':'')+'</summary><p>'+ofEsc(ins.summary||ins.error||'')+'</p>'+(ins.issues||[]).map(i=>'<div><small>• '+(i.severity?'['+ofEsc(i.severity)+'] ':'')+ofEsc([i.where,i.problem,i.fix&&('Fix: '+i.fix)].filter(Boolean).join(' — '))+'</small></div>').join('')+'</details>'\n   +'<details'+(c.status==='awaiting_approval'?' open':'')+'><summary>Content</summary>'+(c.kind==='website'?'<iframe sandbox title=\"Preview\" style=\"width:100%;height:360px;border:1px solid var(--line);border-radius:8px;background:#fff\" srcdoc=\"'+ofEsc(c.body)+'\"></iframe>':'<div class=\"lc-pre\">'+ofEsc(c.body)+(c.hashtags.length?'\\n\\n'+ofEsc(c.hashtags.map(h=>h.startsWith('#')?h:'#'+h).join(' ')):'')+'</div>')\n   +(c.extra?.share_url?'<p><small>🔗 Shares (with credit): <a href=\"'+ofEsc(c.extra.share_url)+'\" target=\"_blank\" rel=\"noopener noreferrer\">'+ofEsc(c.extra.share_url)+'</a></small></p>':'')+(c.media.length?'<div class=\"lc-row\">'+c.media.map(u=>'<a href=\"'+ofEsc(u)+'\" target=\"_blank\" rel=\"noopener\"><img src=\"'+ofEsc(u)+'\" alt=\"'+ofEsc(c.alt_text||'media')+'\" style=\"max-width:140px;max-height:140px;border-radius:8px\" onerror=\"this.replaceWith(document.createTextNode(\\'📎 file\\'))\"></a>').join('')+'</div>':'')+(c.alt_text?'<p><small>Alt text: '+ofEsc(c.alt_text)+'</small></p>':'')+'</details>'\n   +(c.decision_note?'<p><small>Your note: '+ofEsc(c.decision_note)+'</small></p>':'')\n   +(c.status==='published'?'<p>✅ Published '+ofEsc(new Date(c.published_at).toLocaleString())+(pr.url?' — <a href=\"'+ofEsc(pr.url)+'\" target=\"_blank\" rel=\"noopener\">'+ofEsc(pr.url)+'</a>':'')+(pr.manual?' (posted by you)':'')+(pr.id?' — post '+ofEsc(pr.id):'')+(Array.isArray(pr.pages)?(pr.scheduled?' · scheduled '+ofEsc(pr.scheduled):'')+'<br>'+pr.pages.map(x=>(x.ok?'✓ ':'✗ ')+ofEsc(x.page)+(x.ok?'':' — '+ofEsc(x.error))).join('<br>'):'')+'</p>':'')\n   +'<div class=\"agent-actions\">'+(c.status==='published'&&c.platform==='facebook'&&Array.isArray(pr.pages)&&pr.pages.some(x=>x.ok&&x.id&&x.type!=='video')?'<button data-repost=\"'+c.id+'\">♻ Repost to other Pages</button>':'')+(c.status==='awaiting_approval'?'<button class=\"primary\" data-act=\"approve\" data-id=\"'+c.id+'\">✅ Approve</button><button data-act=\"reject\" data-id=\"'+c.id+'\">✗ Reject</button>':'')\n   +(c.status==='approved'?(c.kind==='website'||c.platform==='website'||(c.platform==='facebook'&&d.publishing.facebook)?'<button class=\"primary\" data-act=\"publish\" data-id=\"'+c.id+'\">🚀 Publish</button>':'')+(c.kind!=='website'&&c.platform!=='website'?'<button data-act=\"manual\" data-id=\"'+c.id+'\">Mark as posted</button>':'')+'<button data-act=\"reject\" data-id=\"'+c.id+'\">✗ Withdraw approval</button>':'')+'</div></div>'}).join(''):'<p class=\"api-hint\">Nothing here.</p>')+'<div class=\"api-status\" id=\"apvStatus\"></div>';\n  this.items=d.items;this.fb=fb;\n  box.querySelector('#apvPagesLoad').onclick=()=>this.pages();\n  box.querySelectorAll('[data-repost]').forEach(b=>b.onclick=()=>this.repost(b));\n  box.querySelector('#apvFilter').onchange=e=>{this.filter=e.target.value;this.load()};box.querySelector('#apvListsSave').onclick=async()=>{const ids=v=>v.split(/[\\s,]+/).filter(Boolean);const st=box.querySelector('#apvStatus');try{await apiReq('/api/content/autopublish',{method:'PUT',body:JSON.stringify({pages:ids(box.querySelector('#apvAuto').value)})});await apiReq('/api/content/copy-sources',{method:'PUT',body:JSON.stringify({pages:ids(box.querySelector('#apvCopy').value)})});st.textContent='Saved ✓'}catch(e){st.textContent='⚠ '+e.message+(/sign-in/i.test(e.message)?' (sign in under API Management)':'')}};box.querySelector('#apvRefresh').onclick=()=>this.load();\n  box.querySelectorAll('[data-act]').forEach(b=>b.onclick=async()=>{const act=b.dataset.act,id=b.dataset.id,st=box.querySelector('#apvStatus');\n   if(act==='publish'&&!confirm('Publish this now? This makes it public.'))return;if(act==='manual'&&!confirm('Mark as posted? Do this after you posted it yourself.'))return;\n   const note=(act==='reject'||act==='approve')?(prompt(act==='reject'?'Why reject? (optional)':'Note for the team (optional)')??null):null;if(note===null&&(act==='reject'||act==='approve'))return;\n   b.disabled=true;st.textContent='Working…';try{await apiReq('/api/content/'+id+'/'+(act==='manual'?'publish':act),{method:'POST',body:JSON.stringify(act==='manual'?{mode:'manual'}:{note})});st.textContent='Done ✓';this.load()}\n   catch(e){st.textContent='⚠ '+e.message+(/sign-in/i.test(e.message)?' (sign in under API Management)':'');b.disabled=false}})}};\n// ---- Morning report popup ----\nasync function ofShowReport(force){try{const d=await (await fetch('/api/learning/report')).json();const r=d.report;if(!r){if(force)alert('No morning report yet. It appears after the first night of study.');return}\n if(!force&&localStorage.getItem('offic8-report-seen')===r.run_date)return;\n let m=document.getElementById('ofReport');if(!m){m=document.createElement('div');m.id='ofReport';document.body.append(m)}\n const s=r.stats||{};m.innerHTML='<div class=\"of-modal\"><div class=\"of-modal-head\"><h3>☀ Morning report · '+ofEsc(r.run_date)+'</h3><button type=\"button\" id=\"ofRepClose\">✕</button></div><div class=\"lc-row\">'+'<span class=\"api-badge ok\">'+(s.accepted||0)+' approved</span><span class=\"api-badge bad\">'+(s.rejected||0)+' rejected</span><span class=\"api-badge\">'+(s.pending||0)+' waiting</span>'+(s.errors?'<span class=\"api-badge bad\">'+s.errors+' problems</span>':'')+'</div><div class=\"of-report-text\">'+ofEsc(r.text)+'</div><div class=\"agent-actions\"><button id=\"ofRepLearn\">Open Learning Center</button><button class=\"primary\" id=\"ofRepOk\">Thanks, Secretary</button></div></div>';\n m.hidden=false;const close=()=>{m.hidden=true;localStorage.setItem('offic8-report-seen',r.run_date)};m.querySelector('#ofRepClose').onclick=close;m.querySelector('#ofRepOk').onclick=close;m.querySelector('#ofRepLearn').onclick=()=>{close();showSettings();setSettingsTab('learning')};\n OfficeAudio.play('secretary','greet')}catch{}}\nsetTimeout(()=>ofShowReport(false),2500);\n// ---- Telegram (API Management) ----\nconst TG={async load(){const box=document.getElementById('tgBody');if(!box)return;box.textContent='Loading…';try{const d=await apiReq('/api/telegram');\n box.innerHTML='<div class=\"lc-row\"><span class=\"api-badge '+(d.hasToken?'ok':'bad')+'\">'+(d.hasToken?'✓ Bot token set':'✗ No bot token')+'</span>'+(d.bot?.username?'<span class=\"api-badge ok\">@'+ofEsc(d.bot.username)+'</span>':'')+(d.bot?.error?'<span class=\"api-badge bad\">'+ofEsc(d.bot.error)+'</span>':'')+'<span class=\"api-badge '+(d.linked?'ok':'')+'\">'+(d.linked?'Linked to '+ofEsc(d.chatName):'Not linked')+'</span><span class=\"api-badge '+(d.cloudTts?'ok':'')+'\">'+(d.cloudTts?'✓ Voice-note bubbles (Google Cloud TTS)':'Voice replies as audio files')+'</span></div>'+(d.cloudTts?'':'<details class=\"api-hint\"><summary>Get real voice-note bubbles</summary><ol><li>Google Cloud Console › your project › enable <b>Cloud Text-to-Speech API</b> (billing must be on; the first 1 million Chirp 3 HD characters a month are free).</li><li>APIs &amp; Services › Credentials › <b>Create API key</b>, and restrict it to Cloud Text-to-Speech API.</li><li>Cloudflare › offic8 › Variables and Secrets › add Secret <code>GOOGLE_TTS_API_KEY</code>.</li></ol><p>Agents keep their own Gemini voice names (Kore, Charon, Orus…). Web voice replies use it too (smaller, faster MP3).</p></details>')\n +(d.hasToken?'':'<ol class=\"api-hint\"><li>In Telegram, open <b>@BotFather</b>, send <code>/newbot</code>, and copy the token it gives you.</li><li>Cloudflare dashboard › Workers › <b>offic8</b> › Settings › Variables and Secrets › add a <b>Secret</b> named <code>TELEGRAM_BOT_TOKEN</code> with that token.</li><li>Come back here and press <b>Link my Telegram</b>. Your phone number is not needed.</li></ol>')\n +'<div class=\"agent-actions\"><button class=\"primary\" id=\"tgLink\" '+(d.hasToken?'':'disabled')+'>'+(d.linked?'Re-link':'Link my Telegram')+'</button><button id=\"tgTest\" '+(d.linked?'':'disabled')+'>Send test message</button>'+(d.linked?'<button id=\"tgUnlink\">Unlink</button>':'')+'</div><div class=\"api-status\" id=\"tgStatus\"></div>';\n const st=box.querySelector('#tgStatus');\n box.querySelector('#tgLink').onclick=async()=>{st.textContent='Setting up…';try{const r=await apiReq('/api/telegram/link',{method:'POST'});st.innerHTML='Open <a href=\"'+ofEsc(r.link)+'\" target=\"_blank\" rel=\"noopener\">'+ofEsc(r.link)+'</a> on your phone and press <b>Start</b> (or send <code>/start '+ofEsc(r.code)+'</code> to @'+ofEsc(r.username)+'). The code works for 15 minutes. Then press Refresh. <button id=\"tgRefresh\">Refresh</button>';st.querySelector('#tgRefresh').onclick=()=>TG.load()}catch(e){st.textContent='⚠ '+e.message}};\n box.querySelector('#tgTest').onclick=async()=>{st.textContent='Sending…';try{await apiReq('/api/telegram/test',{method:'POST'});st.textContent='Sent ✓ Check Telegram.'}catch(e){st.textContent='⚠ '+e.message}};\n const ul=box.querySelector('#tgUnlink');if(ul)ul.onclick=async()=>{if(!confirm('Stop sending OFFIC8 messages to this Telegram chat?'))return;await apiReq('/api/telegram/unlink',{method:'POST'}).catch(()=>{});TG.load()};\n }catch(e){box.innerHTML='<p class=\"api-hint\">'+(/sign-in/i.test(e.message)?'Sign in above to set up Telegram.':'⚠ '+ofEsc(e.message))+'</p>'}}};\n\n// ---- Talk to agents: microphone (server speech-to-text) and spoken replies ----\nconst OfficeVoice={on:localStorage.getItem('offic8-voice-replies')==='1',rec:null,chunks:[],player:null,\n wire(){const t=document.getElementById('agentVoiceToggle'),m=document.getElementById('agentMic');if(!t||t.dataset.wired)return;t.dataset.wired=1;m.dataset.wired=1;\n  const paint=()=>{t.textContent=this.on?'🔊':'🔇';t.classList.toggle('on',this.on);t.title=this.on?'Voice replies on — tap to turn off':'Voice replies off — tap so the agent answers out loud'};paint();\n  t.onclick=()=>{this.on=!this.on;localStorage.setItem('offic8-voice-replies',this.on?'1':'0');if(!this.on&&this.player)this.player.pause();paint()};\n  const c=document.getElementById('agentCall');\n  if(!navigator.mediaDevices?.getUserMedia||typeof MediaRecorder==='undefined'){m.disabled=true;m.title='This browser cannot record audio';if(c)c.disabled=true;return}\n  m.onclick=()=>{if(this.inCall)return;this.rec?this.stop():this.start()};\n  if(c){c.onclick=()=>this.inCall?this.hangup():this.call();c.classList.toggle('rec',!!this.inCall)}},\n // Call mode: listen → (stop after ~1.3 s of silence) → transcribe → send → speak the reply → listen again.\n async call(){const c=document.getElementById('agentCall');if(!cur)return;this.inCall=true;this.callAgent=cur.id;c.classList.add('rec');c.textContent='☎';c.title='End call';\n  try{this.stream=await navigator.mediaDevices.getUserMedia({audio:{echoCancellation:true,noiseSuppression:true,autoGainControl:true}})}catch(e){this.hint('⚠ Microphone not allowed: '+e.message);return this.hangup()}\n  this.hint('📞 Call with '+(cur.name||cur.id)+' — just talk. Tap ☎ to hang up.');\n  while(this.inCall&&cur&&cur.id===this.callAgent){\n   const blob=await this.listenOnce();if(!this.inCall)break;if(!blob){continue}\n   this.hint('📞 Got it… thinking');let heard='';\n   try{const r=await fetch('/api/transcribe',{method:'POST',headers:{'content-type':blob.type},body:blob});const d=await r.json().catch(()=>({}));if(!r.ok)throw Error(d.error||'Could not understand');heard=d.text.trim()}catch(e){this.hint('📞 '+e.message+' — try again');continue}\n   if(!heard||/^(\\W|thank you\\.?)$/i.test(heard))continue;\n   if(/^(bye|goodbye|end call|hang up|paalam)\\b/i.test(heard)){this.hint('📞 Call ended.');break}\n   const input=document.getElementById('agentMessage');if(!input)break;input.value=heard;this.lastSay=null;\n   await wcSendActive();\n   if(this.lastSay)await this.lastSay;\n  }\n  this.hangup()},\n listenOnce(){return new Promise(resolve=>{if(!this.stream)return resolve(null);\n  const type=['audio/webm;codecs=opus','audio/webm','audio/mp4','audio/ogg'].find(x=>MediaRecorder.isTypeSupported?.(x))||'';\n  const rec=new MediaRecorder(this.stream,type?{mimeType:type}:undefined),chunks=[];this.callRec=rec;\n  const ctx=new (window.AudioContext||window.webkitAudioContext)(),src=ctx.createMediaStreamSource(this.stream),an=ctx.createAnalyser();an.fftSize=1024;src.connect(an);const buf=new Float32Array(an.fftSize);\n  let spoke=false,quietSince=0,started=Date.now(),raf;\n  rec.ondataavailable=e=>e.data.size&&chunks.push(e.data);\n  rec.onstop=()=>{cancelAnimationFrame(raf);ctx.close().catch(()=>{});this.callRec=null;resolve(spoke&&chunks.length?new Blob(chunks,{type:rec.mimeType||type||'audio/webm'}):null)};\n  const tick=()=>{if(!this.inCall){if(rec.state!=='inactive')rec.stop();return}\n   an.getFloatTimeDomainData(buf);let sum=0;for(const v of buf)sum+=v*v;const level=Math.sqrt(sum/buf.length),now=Date.now();\n   if(level>0.02){spoke=true;quietSince=0;this.hint('📞 🔴 Listening…')}else if(spoke){quietSince||=now;if(now-quietSince>1300){rec.stop();return}}\n   if(now-started>(spoke?60000:30000)){rec.stop();return}\n   raf=requestAnimationFrame(tick)};\n  rec.start();this.hint('📞 Listening… (speak now)');tick()})},\n hangup(){this.inCall=false;if(this.callRec&&this.callRec.state!=='inactive')this.callRec.stop();if(this.stream){this.stream.getTracks().forEach(t=>t.stop());this.stream=null}if(this.player)this.player.pause();const c=document.getElementById('agentCall');if(c){c.classList.remove('rec');c.textContent='📞';c.title='Call mode: talk hands-free'}},\n hint(t){const h=document.getElementById('apHint');if(h)h.textContent=t},\n async start(){const m=document.getElementById('agentMic');try{const stream=await navigator.mediaDevices.getUserMedia({audio:true});const type=['audio/webm;codecs=opus','audio/webm','audio/mp4','audio/ogg'].find(x=>MediaRecorder.isTypeSupported?.(x))||'';\n  this.chunks=[];this.rec=new MediaRecorder(stream,type?{mimeType:type}:undefined);this.rec.ondataavailable=e=>e.data.size&&this.chunks.push(e.data);\n  this.rec.onstop=async()=>{stream.getTracks().forEach(x=>x.stop());const blob=new Blob(this.chunks,{type:this.rec.mimeType||type||'audio/webm'});this.rec=null;m.classList.remove('rec');m.textContent='⏳';this.hint('Listening back… turning your voice into text');\n   try{if(blob.size<1500)throw Error('That was too short — hold on a bit longer.');const r=await fetch('/api/transcribe',{method:'POST',headers:{'content-type':blob.type},body:blob});const d=await r.json().catch(()=>({}));if(!r.ok)throw Error(d.error||'Could not understand the recording.');\n    const input=document.getElementById('agentMessage');input.value=(input.value?input.value+' ':'')+d.text;input.dispatchEvent(new Event('input',{bubbles:true}));this.hint('🎤 '+d.text.slice(0,120));if(this.autoSend!==false)wcSendActive()}\n   catch(e){this.hint('⚠ '+e.message)}finally{m.textContent='🎤'}};\n  this.rec.start();m.classList.add('rec');m.textContent='⏹';this.hint('🔴 Recording… tap ⏹ to send');this.timer=setTimeout(()=>this.stop(),120000)}catch(e){this.hint('⚠ Microphone not allowed: '+e.message)}},\n stop(){clearTimeout(this.timer);if(this.rec&&this.rec.state!=='inactive')this.rec.stop()},\n async say(agent,text){try{if(this.player)this.player.pause();const r=await fetch('/api/speak/'+encodeURIComponent(agent),{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({text})});if(!r.ok){const d=await r.json().catch(()=>({}));throw Error(d.error||'Voice failed')}const url=URL.createObjectURL(await r.blob());const p=this.player=new Audio(url);p.volume=OfficeAudio.cfg.volume;await new Promise(res=>{p.onended=p.onpause=p.onerror=()=>{URL.revokeObjectURL(url);res()};p.play().catch(res)})}catch(e){this.hint('🔇 Voice reply failed: '+e.message);OfficeAudio.play(agent,'done')}}\n};\n\n// ---- Phone contacts (approved people the Secretary may call, with owner approval) ----\nconst PC={data:null,async load(){const box=document.getElementById('pcBody');if(!box)return;box.textContent='Loading…';try{this.data=await apiReq('/api/phone/contacts');this.render()}catch(e){box.innerHTML='<p class=\"api-hint\">'+(/sign-in/i.test(e.message)?'Sign in above to manage phone contacts.':'⚠ '+ofEsc(e.message))+'</p>'}},\n render(){const d=this.data,box=document.getElementById('pcBody');const st={sent:'🎙 Sent on Telegram',awaiting_approval:'⏳ Waiting for your OK',calling:'📞 Calling…',answered:'✅ Answered',cancelled:'✖ Cancelled',failed:'⚠ Failed','no-answer':'📵 No answer',busy:'📵 Busy',canceled:'✖ Cancelled'};\n  box.innerHTML=(d.twilio?'':'<p class=\"api-hint\">Phone calls are off (no Twilio). Contacts can still get <b>Telegram voice messages</b>: save the contact, press <b>Link Telegram</b>, and send them the invite link. They tap Start once.</p>')\n  +'<div class=\"lc-row\"><label>Your name in the intro <input id=\"pcOwner\" maxlength=\"60\" placeholder=\"e.g. Adrian\" value=\"'+ofEsc(d.ownerName)+'\"></label><label>Reply language <select id=\"pcLang\">'+[['en-US','English'],['fil-PH','Filipino'],['en-GB','English (UK)']].map(([v,l])=>'<option value=\"'+v+'\" '+(d.replyLanguage===v?'selected':'')+'>'+l+'</option>').join('')+'</select></label></div><div class=\"api-grid\"><label><input type=\"checkbox\" id=\"pcLive\" '+(d.live?.enabled!==false?'checked':'')+(d.live?.available?'':' disabled')+'> Live conversation (Gemini Live: the agent listens and answers in real time, English/Filipino)</label><label>Live model <input id=\"pcLiveModel\" value=\"'+ofEsc(d.live?.model||'')+'\" placeholder=\"automatic\"></label><label>Max minutes per call <input id=\"pcLiveMax\" type=\"number\" min=\"1\" max=\"20\" value=\"'+(d.live?.maxMinutes||8)+'\"></label></div>'+(d.live?.available?'':'<p><small>Live calls need the LIVE_CALL Durable Object (added in wrangler.toml); until it is deployed, calls use the classic speak-then-listen mode.</small></p>')\n  +'<p class=\"api-hint\">Intro the contact hears: “Hi <i>name</i>, this is the Secretary, an AI assistant calling on behalf of '+ofEsc(d.ownerName||'<i>your name</i>')+'.”</p>'\n  +'<div class=\"api-matrix-wrap\"><table class=\"api-matrix\"><thead><tr><th>Name</th><th>Relation</th><th>Mobile (+63…, optional)</th><th>Notes for the agent (customer record)</th><th>Telegram</th><th></th></tr></thead><tbody id=\"pcRows\">'+d.contacts.map(c=>this.row(c)).join('')+'</tbody></table></div>'\n  +'<div class=\"agent-actions\"><button id=\"pcAdd\">＋ Add contact</button><button class=\"primary\" id=\"pcSave\">Save contacts</button></div><div class=\"api-status\" id=\"pcStatus\"></div>'\n  +'<h3 style=\"margin-top:14px\">Recent call requests</h3>'+(d.calls.length?d.calls.map(c=>'<div class=\"lc-log\"><b>'+ofEsc(c.contact_name)+'</b> · '+(st[c.status]||ofEsc(c.status))+' · <small>'+ofEsc(new Date(c.created_at).toLocaleString())+'</small><br><small>'+(c.channel==='telegram'?'🎙 Telegram':'📞 Phone')+' · Message: '+ofEsc(c.message)+'</small>'+(c.reply?'<br>💬 Reply: “'+ofEsc(c.reply)+'”':'')+(c.detail&&c.status==='failed'?'<br><small>'+ofEsc(c.detail)+'</small>':'')+(c.status==='awaiting_approval'?'<div class=\"agent-actions\"><button class=\"primary\" data-pcok=\"'+c.id+'\">'+(c.channel==='telegram'?'✅ Send now':'✅ Call now')+'</button><button data-pcno=\"'+c.id+'\">✖ Cancel</button></div>':'')+'</div>').join(''):'<p class=\"api-hint\">No call requests yet. Ask the Secretary, e.g. “call my wife and ask if she is okay”.</p>');\n  const q=x=>box.querySelector(x);\n  q('#pcAdd').onclick=()=>{q('#pcRows').insertAdjacentHTML('beforeend',this.row({id:'',name:'',relation:'',phone:'',notes:''}));this.wireRows()};\n  q('#pcSave').onclick=async()=>{const contacts=[...box.querySelectorAll('#pcRows tr')].map(tr=>({id:tr.dataset.id||undefined,name:tr.querySelector('[data-f=name]').value,relation:tr.querySelector('[data-f=relation]').value,phone:tr.querySelector('[data-f=phone]').value,notes:tr.querySelector('[data-f=notes]')?.value||''}));q('#pcStatus').textContent='Saving…';try{await apiReq('/api/phone/contacts',{method:'PUT',body:JSON.stringify({ownerName:q('#pcOwner').value,replyLanguage:q('#pcLang').value,live:{enabled:q('#pcLive').checked,model:q('#pcLiveModel').value,maxMinutes:Number(q('#pcLiveMax').value)||8},contacts})});q('#pcStatus').textContent='Saved ✓';this.load()}catch(e){q('#pcStatus').textContent='⚠ '+e.message}};\n  box.querySelectorAll('[data-pcok],[data-pcno]').forEach(b=>b.onclick=async()=>{const id=b.dataset.pcok||b.dataset.pcno,ok=!!b.dataset.pcok;if(ok&&!confirm('Send / place this now?'))return;b.disabled=true;try{await apiReq('/api/phone/contact-calls/'+id+'/'+(ok?'approve':'reject'),{method:'POST'})}catch(e){alert(e.message)}this.load()});\n  this.wireRows()},\n row(c){return '<tr data-id=\"'+ofEsc(c.id)+'\"><td><input data-f=\"name\" maxlength=\"60\" value=\"'+ofEsc(c.name)+'\" placeholder=\"e.g. Maria\"></td><td><input data-f=\"relation\" maxlength=\"40\" value=\"'+ofEsc(c.relation)+'\" placeholder=\"e.g. wife\"></td><td><input data-f=\"phone\" value=\"'+ofEsc(c.phone)+'\" placeholder=\"+639171234567 (optional)\"></td><td><textarea data-f=\"notes\" maxlength=\"1000\" rows=\"2\" placeholder=\"e.g. regular customer, orders 2 kg barako monthly, prefers Taglish\">'+ofEsc(c.notes||'')+'</textarea></td><td>'+(!c.id?'<small>save first</small>':c.telegram?'✅ '+ofEsc(c.telegramName||'linked')+' <button data-tgun=\"'+c.id+'\">Unlink</button>':'<button data-tglink=\"'+c.id+'\">Link Telegram</button>')+'</td><td><button data-pcdel>🗑</button></td></tr>'},\n wireRows(){document.querySelectorAll('#pcRows [data-pcdel]').forEach(b=>b.onclick=()=>b.closest('tr').remove());\n  document.querySelectorAll('#pcRows [data-tglink]').forEach(b=>b.onclick=async()=>{const st=document.getElementById('pcStatus');try{const r=await apiReq('/api/phone/contacts/'+b.dataset.tglink+'/telegram',{method:'POST'});st.innerHTML='Send this invite link to the contact (e.g. by Messenger or SMS). When they open it and tap <b>Start</b>, they are linked. It works once, for 24 hours:<br><input readonly style=\"width:100%\" value=\"'+ofEsc(r.link)+'\" onclick=\"this.select()\"> <button id=\"pcCopy\">Copy link</button> <button id=\"pcRefresh\">Refresh</button>';document.getElementById('pcCopy').onclick=()=>navigator.clipboard?.writeText(r.link);document.getElementById('pcRefresh').onclick=()=>this.load()}catch(e){st.textContent='⚠ '+e.message}});\n  document.querySelectorAll('#pcRows [data-tgun]').forEach(b=>b.onclick=async()=>{if(!confirm('Unlink this contact\\'s Telegram?'))return;await apiReq('/api/phone/contacts/'+b.dataset.tgun+'/telegram-unlink',{method:'POST'}).catch(e=>alert(e.message));this.load()})}};\n\nconst RP={E:null,wb:null,src:null,blob:null,url:null,name:'',saved:null,facts:null,sheetIdx:0,\n async eng(){return this.E||(this.E=await import('/report-engine.js'))},\n load(){const box=document.getElementById('rpRoot');if(!box||box.dataset.ready)return;box.dataset.ready='1';\n  box.innerHTML='<div class=\"agent-actions\"><button class=\"primary\" id=\"rpChoose\">📂 Choose a workbook (.xlsx / .csv)</button><button id=\"rpPick\">🗂 From the agents\\' files</button><input type=\"file\" id=\"rpFile\" accept=\".xlsx,.xlsm,.csv,.tsv,.txt\" hidden></div><div id=\"rpPickList\"></div><div id=\"rpStatus\" class=\"api-status\"></div><div id=\"rpForm\"></div><div id=\"rpResult\"></div>';\n  box.querySelector('#rpChoose').onclick=()=>box.querySelector('#rpFile').click();\n  box.querySelector('#rpFile').onchange=async e=>{const f=e.target.files[0];e.target.value='';if(f)this.open(new Uint8Array(await f.arrayBuffer()),f.name,null)};\n  box.querySelector('#rpPick').onclick=()=>this.pickList()},\n status(t,bad){const s=document.getElementById('rpStatus');if(s){s.textContent=t||'';s.style.color=bad?'#c0392b':''}},\n agentLabel(id){return (R.find(r=>r.id===id)||{}).name||'Analyst'},\n async pickList(){const el=document.getElementById('rpPickList');el.innerHTML='<p class=\"api-hint\">Looking for workbooks in the agents\\' files…</p>';\n  const lists=await Promise.all(R.map(r=>fetch('/api/work-files/'+encodeURIComponent(r.id)).then(x=>x.ok?x.json():[]).then(a=>a.map(f=>({...f,agent:r.id}))).catch(()=>[])));\n  const files=lists.flat().filter(f=>/\\.(xlsx|xlsm|csv|tsv)$/i.test(f.name||'')).sort((a,b)=>new Date(b.uploaded)-new Date(a.uploaded));\n  if(!files.length){el.innerHTML='<p class=\"api-hint\">No .xlsx or .csv files in the agents\\' Files tabs yet. Choose one from this device instead.</p>';return}\n  el.innerHTML='<div class=\"rp-pick\">'+files.slice(0,40).map((f,i)=>'<button data-i=\"'+i+'\">📄 '+ofEsc(f.name)+' <small>'+ofEsc(this.agentLabel(f.agent))+' · '+formatFileSize(f.size)+'</small></button>').join('')+'</div>';\n  el.querySelectorAll('[data-i]').forEach(b=>b.onclick=()=>this.fromFile(files[+b.dataset.i].agent,files[+b.dataset.i]))},\n async fromFile(agent,file){showSettings();setSettingsTab('reports');document.getElementById('rpPickList').innerHTML='';this.status('Loading '+file.name+'…');\n  try{const r=await fetch('/api/work-files/'+encodeURIComponent(agent)+'/'+encodeURIComponent(file.id),{credentials:'same-origin'});if(!r.ok)throw new Error('Could not load the file ('+r.status+').');await this.open(new Uint8Array(await r.arrayBuffer()),file.name,{agent,id:file.id})}catch(e){this.status('⚠ '+e.message,true)}},\n async open(bytes,name,src){this.status('Reading '+name+'…');document.getElementById('rpResult').innerHTML='';\n  try{const E=await this.eng();this.wb=await E.readWorkbook(bytes,name);this.src={name,...(src||{})};document.getElementById('rpPickList').innerHTML='';\n   const vis=this.wb.sheets.filter(s=>!s.hidden&&s.rows.length);const best=(vis.length?vis:this.wb.sheets).slice().sort((a,b)=>b.rows.length-a.rows.length)[0];this.sheetIdx=this.wb.sheets.indexOf(best);this.status('');this.form()}\n  catch(e){this.status('⚠ '+e.message,true)}},\n values(col){const E=this.E,s=this.wb.sheets[this.sheetIdx],m=new Map();for(const r of s.rows){const v=r[col.index];if(v===null||v===undefined)continue;const k=v instanceof Date?E.fmtDate(v):typeof v==='number'?String(v):String(v).trim().replace(/\\s+/g,' ');const key=k.toLowerCase();const e=m.get(key);if(e)e[1]++;else m.set(key,[k,1])}return [...m.values()].sort((a,b)=>b[1]-a[1]).slice(0,300)},\n form(){const E=this.E,wb=this.wb,s=wb.sheets[this.sheetIdx],prof=E.profileTable(s),d=E.suggestOptions(s,prof);this.prof=prof;\n  const cols=prof.columns.filter(c=>c.type!=='empty');\n  const opts=(list,sel,none)=>(none!==undefined?'<option value=\"\">'+none+'</option>':'')+list.map(c=>'<option value=\"'+ofEsc(c.name)+'\"'+(c.name===sel?' selected':'')+'>'+ofEsc(c.name)+'</option>').join('');\n  const groupable=cols.filter(c=>c.type!=='date'&&(c.role!=='measure'||c.unique<=30));\n  const measures=cols.filter(c=>c.type==='number'&&c.role==='measure');\n  const dates=cols.filter(c=>c.type==='date');\n  const filterable=cols.filter(c=>c.unique<=300);\n  const el=document.getElementById('rpForm');\n  el.innerHTML='<div class=\"settings-card rp-card\"><h3>📄 '+ofEsc(this.src.name)+'</h3><p class=\"api-hint\">'+s.rows.length.toLocaleString()+' rows · '+cols.length+' columns'+(s.notes.length?' · '+ofEsc(s.notes.join(' ')):'')+'</p>'\n   +'<div class=\"api-grid\">'\n   +'<label>Sheet<select id=\"rpSheet\">'+wb.sheets.map((x,i)=>'<option value=\"'+i+'\"'+(i===this.sheetIdx?' selected':'')+'>'+ofEsc(x.name)+' ('+x.rows.length+' rows'+(x.hidden?', hidden':'')+')</option>').join('')+'</select></label>'\n   +'<label>Report title<input id=\"rpTitle\" maxlength=\"120\" value=\"'+ofEsc(d.title)+'\" placeholder=\"'+ofEsc((n=>n.charAt(0).toUpperCase()+n.slice(1))(this.src.name.replace(/\\.[^.]+$/,'').replace(/[_-]+/g,' ').trim()+' report'))+'\"></label>'\n   +'<label>Break down by<select id=\"rpGroup\">'+opts(groupable,d.groupBy,'(no breakdown)')+'</select></label>'\n   +'<label>Number to total<select id=\"rpMeasure\">'+opts(measures,d.measure,'(count records only)')+'</select></label>'\n   +'<label>Show<select id=\"rpAgg\"><option value=\"sum\"'+(d.measureAgg==='sum'?' selected':'')+'>Totals</option><option value=\"average\"'+(d.measureAgg==='average'?' selected':'')+'>Averages</option></select></label>'\n   +'<label>Date column (monthly chart)<select id=\"rpDate\">'+opts(dates,d.dateColumn,'(none)')+'</select></label>'\n   +'<label>From date<input id=\"rpFrom\" type=\"date\"></label><label>To date<input id=\"rpTo\" type=\"date\"></label>'\n   +'<label>Only rows where…<select id=\"rpFCol\">'+opts(filterable,'','(all rows)')+'</select></label>'\n   +'<label>…is one of<select id=\"rpFVal\" multiple size=\"4\" disabled></select></label>'\n   +'<label>Rows in the data table<input id=\"rpRows\" type=\"number\" min=\"0\" max=\"5000\" value=\"'+d.maxRows+'\"></label>'\n   +'<label>Sort the table by<select id=\"rpSort\">'+opts(cols,'','(original order)')+'</select></label>'\n   +'<label>Order<select id=\"rpDir\"><option value=\"\">Automatic</option><option value=\"desc\">Highest / newest first</option><option value=\"asc\">Lowest / oldest first</option></select></label>'\n   +'</div><details class=\"rp-details\"><summary>Columns in the data table (<span id=\"rpColN\">'+d.columns.length+'</span> chosen)</summary><div class=\"rp-cols\">'+cols.map(c=>'<label><input type=\"checkbox\" value=\"'+ofEsc(c.name)+'\"'+(d.columns.includes(c.name)?' checked':'')+'> '+ofEsc(c.name)+' <small>'+c.type+'</small></label>').join('')+'</div></details>'\n   +'<label class=\"rp-ai\"><input type=\"checkbox\" id=\"rpAI\"> ✨ Add AI insights (the Analyst gets only the totals, never the rows)</label><input id=\"rpFocus\" class=\"rp-focus\" maxlength=\"300\" placeholder=\"What should the insights focus on? (optional, e.g. which barangays need follow-up)\">'\n   +'<div class=\"agent-actions\"><button class=\"primary\" id=\"rpMake\">📊 Make the PDF report</button></div></div>';\n  const q=id=>document.getElementById(id);\n  q('rpSheet').onchange=()=>{this.sheetIdx=+q('rpSheet').value;document.getElementById('rpResult').innerHTML='';this.form()};\n  q('rpFCol').onchange=()=>{const c=prof.columns.find(x=>x.name===q('rpFCol').value),v=q('rpFVal');if(!c){v.innerHTML='';v.disabled=true;return}v.disabled=false;v.innerHTML=this.values(c).map(([k,n])=>'<option value=\"'+ofEsc(k)+'\">'+ofEsc(k)+' ('+n+')</option>').join('')};\n  el.querySelectorAll('.rp-cols input').forEach(x=>x.onchange=()=>{q('rpColN').textContent=el.querySelectorAll('.rp-cols input:checked').length});\n  q('rpMake').onclick=()=>this.make()},\n async make(){const E=this.E,s=this.wb.sheets[this.sheetIdx],q=id=>document.getElementById(id),btn=q('rpMake');btn.disabled=true;\n  try{const fv=[...q('rpFVal').selectedOptions].map(o=>o.value);\n   const opts={title:q('rpTitle').value.trim(),groupBy:q('rpGroup').value,measure:q('rpMeasure').value,measureAgg:q('rpAgg').value,dateColumn:q('rpDate').value,dateFrom:q('rpFrom').value,dateTo:q('rpTo').value,filter:q('rpFCol').value&&fv.length?{column:q('rpFCol').value,values:fv}:null,columns:[...document.querySelectorAll('#rpForm .rp-cols input:checked')].map(x=>x.value),maxRows:Math.max(0,Math.min(5000,Number(q('rpRows').value)||0)),sortBy:q('rpSort').value,sortDir:q('rpDir').value,source:this.src.name};\n   if((opts.dateFrom||opts.dateTo)&&!opts.dateColumn)throw new Error('Choose a date column for the date range.');\n   this.status('Calculating…');await new Promise(r=>setTimeout(r,20));\n   let {spec,facts}=E.buildReport(s,opts);\n   if(!facts.rows)throw new Error('No rows match these filters.');\n   let note='';\n   if(q('rpAI').checked){this.status('The Analyst is writing insights from the totals…');try{const r=await apiReq('/api/reports/insights',{method:'POST',body:JSON.stringify({agent:'analyst',facts,focus:q('rpFocus').value.trim()})});spec=E.withInsights(spec,r.insights,r.recommendations,r.by)}catch(e){note='AI insights were skipped: '+(/sign-in/i.test(e.message)?'sign in under API Management first.':e.message)}}\n   this.status('Drawing the PDF…');const bytes=await E.renderReportPdf(spec);\n   this.blob=new Blob([bytes],{type:'application/pdf'});this.name=String(spec.title||'Report').replace(/[\\\\/:*?\"<>|]+/g,' ').replace(/\\s+/g,' ').trim().slice(0,80)+'.pdf';this.saved=null;this.facts=facts;\n   this.status(note,Boolean(note));this.result()}\n  catch(e){this.status('⚠ '+e.message,true)}finally{btn.disabled=false}},\n result(){const el=document.getElementById('rpResult'),agent=this.src.agent||'analyst',kb=Math.max(1,Math.round(this.blob.size/1024)),app=Boolean(window.Capacitor);\n  el.innerHTML='<div class=\"settings-card rp-card\"><h3>✅ '+ofEsc(this.name)+'</h3><p class=\"api-hint\">'+kb+' KB · '+ofEsc(this.facts.summary[0]||'')+'</p><div class=\"agent-actions\"><button class=\"primary\" id=\"rpDl\">⬇ Download</button><button id=\"rpSave\">💾 Save to '+ofEsc(this.agentLabel(agent))+'\\'s files</button><button id=\"rpTg\">✈ Send to my Telegram</button></div><div id=\"rpOut\" class=\"api-status\">'+(app?'In the phone app, use ✈ Send to my Telegram to open or share the PDF.':'')+'</div>'+(navigator.pdfViewerEnabled?'<iframe id=\"rpPrev\" class=\"rp-prev\" title=\"Report preview\"></iframe>':'')+'</div>';\n  if(this.url)URL.revokeObjectURL(this.url);this.url=URL.createObjectURL(this.blob);const fr=document.getElementById('rpPrev');if(fr)fr.src=this.url;\n  const out=t=>{document.getElementById('rpOut').textContent=t};\n  document.getElementById('rpDl').onclick=()=>{const a=document.createElement('a');a.href=this.url;a.download=this.name;document.body.appendChild(a);a.click();a.remove()};\n  document.getElementById('rpSave').onclick=async()=>{out('Saving…');try{await this.save();out('Saved to '+this.agentLabel(this.saved.agent)+'\\'s Files tab ✓')}catch(e){out('⚠ '+e.message)}};\n  document.getElementById('rpTg').onclick=async()=>{out('Sending…');try{await this.save();await apiReq('/api/reports/telegram',{method:'POST',body:JSON.stringify({agent:this.saved.agent,id:this.saved.id})});out('Sent to your Telegram ✓ (also saved in '+this.agentLabel(this.saved.agent)+'\\'s files)')}catch(e){out('⚠ '+(/sign-in/i.test(e.message)?'Sign in under API Management to send to Telegram.':e.message))}}},\n async save(){if(this.saved)return this.saved;const agent=this.src.agent||'analyst';\n  const r=await fetch('/api/work-files/'+encodeURIComponent(agent),{method:'POST',credentials:'same-origin',headers:{'content-type':'application/pdf','x-file-name':encodeURIComponent(this.name)},body:this.blob});\n  const d=await r.json().catch(()=>({}));if(!r.ok)throw new Error(d.error||'Could not save the PDF ('+r.status+').');this.saved={agent,id:d.id};return this.saved}};\n</script></body></html>";

const DEFAULT_AGENTS = [
  { id: "secretary", name: "Secretary", title: "Chief Coordinator", role: "coordination, administration, planning, and reporting", color: "#3b6fd4" },
  { id: "analyst", name: "Analyst", title: "Research & Intelligence Specialist", role: "research, data analysis, evidence gathering, and reports", color: "#8a5cc2" },
  { id: "inspector", name: "Inspector", title: "Quality & Verification", role: "quality assurance, compliance checks, verification, and findings", color: "#c0563f" },
  { id: "developer", name: "Developer", title: "Software Developer", role: "software development, debugging, and implementation", color: "#2e9a6a" },
  { id: "architect", name: "Architect", title: "Systems Architect", role: "system architecture, technical planning, and workflow design", color: "#b5832d" },
  { id: "barista", name: "Barista", title: "Cafe Operations", role: "cafe operations, menu, product, and customer experience tasks", color: "#8b5a3c" },
  { id: "social", name: "Social Media", title: "Social Media Specialist", role: "social media strategy, captions, and content planning", color: "#d0457f" },
  { id: "transcriptionist", name: "Transcriptionist", title: "Audio & Records", role: "audio/video transcription and meeting notes", color: "#3a8fa8" },
  { id: "health", name: "Business Manager", title: "Online Business & E-commerce", role: "online selling and e-commerce: Shopee, Lazada, TikTok Shop, Facebook; product research and sourcing (Alibaba, 1688, local suppliers); dropshipping; pricing, profit and marketing", color: "#5a9a3a" }
];
let AGENTS = new Set(DEFAULT_AGENTS.map(a => a.id));
let AGENT_INFO = new Map(DEFAULT_AGENTS.map(a => [a.id, a]));
let agentsLoadedAt = 0;
async function loadAgents(env, force = false) {
  if (!force && agentsLoadedAt && Date.now() - agentsLoadedAt < 15000) return;
  await ensureTables(env);
  const rows = (await env.DB.prepare("SELECT id,name,title,role,mission,color FROM offic8_agents WHERE active=1 ORDER BY sort, created_at").all()).results || [];
  if (rows.length) { AGENTS = new Set(rows.map(r => r.id)); AGENT_INFO = new Map(rows.map(r => [r.id, r])); }
  agentsLoadedAt = Date.now();
}
const agentName = id => id === "you" ? "User" : (AGENT_INFO.get(id)?.name || id);
const agentRole = id => AGENT_INFO.get(id)?.role || AGENT_INFO.get(id)?.mission || "your assigned specialist responsibilities";

function json(data, status = 200, extraHeaders = {}) {
  return Response.json(data, { status, headers: { "cache-control": "no-store", ...extraHeaders } });
}
function cleanBaseUrl(value) { return String(value || "").trim().replace(/\/+$/, ""); }
function cookieValue(request, name) {
  const raw = request.headers.get("Cookie") || "";
  const part = raw.split(";").map(x => x.trim()).find(x => x.startsWith(name + "="));
  return part ? decodeURIComponent(part.slice(name.length + 1)) : "";
}
function b64(bytes) {
  let s = ""; for (const b of new Uint8Array(bytes)) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/g, "");
}
function unb64(value) {
  const s = value.replace(/-/g, "+").replace(/_/g, "/");
  const raw = atob(s + "=".repeat((4 - s.length % 4) % 4));
  return Uint8Array.from(raw, c => c.charCodeAt(0));
}
async function hmac(secret, value) {
  const key = await crypto.subtle.importKey("raw", new TextEncoder().encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return b64(await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(value)));
}
async function passwordHash(password, salt) {
  const material = await crypto.subtle.importKey("raw", new TextEncoder().encode(password), "PBKDF2", false, ["deriveBits"]);
  const bits = await crypto.subtle.deriveBits({ name: "PBKDF2", salt: unb64(salt), iterations: 100000, hash: "SHA-256" }, material, 256);
  return b64(bits);
}
let tablesReady = false;
const SCHEMA_VERSION = "2026-12-05-feedback";
async function ensureTables(env) {
  if (tablesReady) return;
  // One cheap check instead of ~30 setup statements on every cold start (free-tier D1 query limit).
  try { const v = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='schema-version'").first(); if (v && v.value === JSON.stringify(SCHEMA_VERSION)) { tablesReady = true; return; } } catch {}
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_admin (id INTEGER PRIMARY KEY CHECK (id = 1), salt TEXT NOT NULL, password_hash TEXT NOT NULL, created_at TEXT NOT NULL)").run();
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_agent_models (agent_id TEXT PRIMARY KEY, model_name TEXT NOT NULL, updated_at TEXT NOT NULL)").run();
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_tasks (id TEXT PRIMARY KEY, parent_id TEXT, assigned_by TEXT NOT NULL, agent_id TEXT NOT NULL, title TEXT NOT NULL, instructions TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'queued', result TEXT, error TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL, completed_at TEXT)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_tasks_agent_created ON offic8_tasks(agent_id, created_at DESC)").run();
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_chat_messages (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, role TEXT NOT NULL, text TEXT NOT NULL, created_at TEXT NOT NULL)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_chat_agent_created ON offic8_chat_messages(agent_id, created_at)").run();
  await env.DB.batch([
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_agents (id TEXT PRIMARY KEY, name TEXT NOT NULL, title TEXT, role TEXT, mission TEXT, color TEXT, active INTEGER NOT NULL DEFAULT 1, sort INTEGER NOT NULL DEFAULT 100, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_conversations (id TEXT PRIMARY KEY, kind TEXT NOT NULL, title TEXT, members TEXT NOT NULL, created_at TEXT NOT NULL, updated_at TEXT NOT NULL, last_message_at TEXT)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_messages (id TEXT PRIMARY KEY, conversation_id TEXT NOT NULL, sender TEXT NOT NULL, recipient TEXT, text TEXT NOT NULL, attachments TEXT, task_id TEXT, created_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_messages_conv_created ON offic8_messages(conversation_id, created_at)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_messages_created ON offic8_messages(created_at)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_conversations_last ON offic8_conversations(last_message_at)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_agent_assignments (agent_id TEXT NOT NULL, kind TEXT NOT NULL, model_name TEXT NOT NULL, fallback_model TEXT, updated_at TEXT NOT NULL, PRIMARY KEY (agent_id, kind))"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_agent_keys (agent_id TEXT PRIMARY KEY, key_enc TEXT NOT NULL, key_alias TEXT, key_hint TEXT, blocked INTEGER NOT NULL DEFAULT 0, models TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_models (alias TEXT PRIMARY KEY, name TEXT NOT NULL, kind TEXT NOT NULL, provider TEXT NOT NULL, model TEXT NOT NULL, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_media_jobs (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, provider_id TEXT NOT NULL, model TEXT NOT NULL, prompt TEXT NOT NULL, status TEXT NOT NULL, error TEXT, file_url TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)")
  ]);
  await env.DB.prepare("INSERT OR IGNORE INTO offic8_agent_assignments (agent_id,kind,model_name,updated_at) SELECT agent_id,'chat',model_name,updated_at FROM offic8_agent_models").run();
  const now = new Date().toISOString();
  await env.DB.batch(DEFAULT_AGENTS.map((a, i) => env.DB.prepare("INSERT OR IGNORE INTO offic8_agents (id,name,title,role,color,active,sort,created_at,updated_at) VALUES (?,?,?,?,?,1,?,?,?)").bind(a.id, a.name, a.title, a.role, a.color, i, now, now)));
  // one-time move of saved direct chats from the first chat table (idempotent: same ids)
  await env.DB.batch([
    env.DB.prepare("INSERT OR IGNORE INTO offic8_conversations (id,kind,title,members,created_at,updated_at,last_message_at) SELECT 'direct:'||agent_id,'direct',NULL,'[\"you\",\"'||agent_id||'\"]',MIN(created_at),MAX(created_at),MAX(created_at) FROM offic8_chat_messages GROUP BY agent_id"),
    env.DB.prepare("INSERT OR IGNORE INTO offic8_messages (id,conversation_id,sender,recipient,text,created_at) SELECT id,'direct:'||agent_id,CASE role WHEN 'user' THEN 'you' ELSE agent_id END,CASE role WHEN 'user' THEN agent_id ELSE 'you' END,text,created_at FROM offic8_chat_messages")
  ]);
  await env.DB.batch(learningTableStatements(env));
  await env.DB.batch(curriculumTableStatements(env));
  try { await env.DB.prepare("ALTER TABLE offic8_content ADD COLUMN extra TEXT").run(); } catch {} // already added
  await env.DB.prepare("INSERT INTO offic8_settings (key,value,updated_at) VALUES ('schema-version',?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at").bind(JSON.stringify(SCHEMA_VERSION), new Date().toISOString()).run();
  tablesReady = true;
}
function conversationIdFor(kind, members) {
  if (kind === "direct") return "direct:" + members.find(m => m !== "you");
  if (kind === "pair") return "pair:" + [...members].sort().join(":");
  if (kind === "app") return "app:" + members.find(m => m !== "you");
  return kind;
}
async function postMessage(env, { kind, members, sender, recipient = null, text, attachments = null, taskId = null, at = null, title = null, conv = null }) {
  const convId = conv || conversationIdFor(kind, members);
  const ts = at || new Date().toISOString();
  await env.DB.batch([
    env.DB.prepare("INSERT INTO offic8_conversations (id,kind,title,members,created_at,updated_at,last_message_at) VALUES (?,?,?,?,?,?,?) ON CONFLICT(id) DO UPDATE SET updated_at=excluded.updated_at, last_message_at=excluded.last_message_at, members=excluded.members")
      .bind(convId, kind, title, JSON.stringify(members), ts, ts, ts),
    env.DB.prepare("INSERT INTO offic8_messages (id,conversation_id,sender,recipient,text,attachments,task_id,created_at) VALUES (?,?,?,?,?,?,?,?)")
      .bind(crypto.randomUUID(), convId, sender, recipient, String(text).slice(0, 32000), attachments ? JSON.stringify(attachments) : null, taskId, ts)
  ]);
  return convId;
}
async function isSetup(env) {
  await ensureTables(env);
  const row = await env.DB.prepare("SELECT id FROM offic8_admin WHERE id=1").first();
  return Boolean(row);
}
async function authenticated(request, env) {
  const token = cookieValue(request, "offic8_admin");
  if (!token || !env.OFFIC8_ADMIN_SESSION_SECRET) return false;
  const [exp, signature] = token.split(".");
  if (!exp || !signature || Number(exp) < Math.floor(Date.now() / 1000)) return false;
  const expected = await hmac(env.OFFIC8_ADMIN_SESSION_SECRET, exp);
  return signature === expected;
}
function sessionCookie(exp, signature) {
  return "offic8_admin=" + encodeURIComponent(exp + "." + signature) + "; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=28800";
}
function clearSessionCookie() {
  return "offic8_admin=; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=0";
}
function sameOrigin(request) {
  const origin = request.headers.get("Origin");
  return !origin || origin === new URL(request.url).origin;
}
async function adminRequired(request, env) {
  if (!await authenticated(request, env)) return json({ error: "Admin sign-in required." }, 401);
  if (!sameOrigin(request)) return json({ error: "Cross-origin request blocked." }, 403);
  return null;
}
async function liteRequest(env, path, options = {}, admin = false, keyOverride = null, raw = false) {
  const base = cleanBaseUrl(env.LITELLM_BASE_URL);
  const key = keyOverride || (admin ? env.LITELLM_MASTER_KEY : (env.LITELLM_API_KEY || env.LITELLM_MASTER_KEY));
  if (!base || !key) throw new Error(admin ? "LiteLLM management is not configured. Set LITELLM_BASE_URL and LITELLM_MASTER_KEY." : "LiteLLM inference is not configured.");
  // LiteLLM on Cloud Run + Neon can briefly fail while the instance or database wakes up; retry those cases.
  const transient = (status, message) => [502, 503, 504].includes(status) || /temporarily unreachable|service unavailable|connection (?:refused|reset)|timed? ?out|cold start/i.test(message || "");
  let lastError;
  for (let attempt = 0; attempt < 3; attempt++) {
    if (attempt) await new Promise(r => setTimeout(r, attempt * 2000));
    let response;
    try {
      response = await fetch(base + path, {
        ...options,
        headers: { authorization: "Bearer " + key, "content-type": "application/json", ...(options.headers || {}) },
        signal: AbortSignal.timeout(path === "/chat/completions" || path.startsWith("/key") || path.startsWith("/model") ? 25000 : 60000)
      });
    } catch (error) {
      lastError = new Error("Could not reach LiteLLM (gateway did not answer in time): " + String(error?.message || error).slice(0, 200));
      lastError.gateway = true;
      continue;
    }
    if (raw && response.ok) return response;
    const data = await response.json().catch(() => ({}));
    if (response.ok) return data;
    const message = String(data?.error?.message || data?.detail || data?.error || "LiteLLM request failed (" + response.status + ").").slice(0, 500);
    lastError = new Error(message);
    if (/authentication database|temporarily unreachable/i.test(message)) lastError.gateway = true;
    if (!transient(response.status, message)) break;
  }
  if (lastError?.gateway) lastError.message = "LiteLLM gateway problem: " + lastError.message.replace(/^LiteLLM gateway problem: /, "") + " (check the Neon database and Cloud Run service behind LiteLLM).";
  throw lastError;
}
function providerModel(provider, model) {
  const p = String(provider || "").trim().toLowerCase();
  const aliases = { "google":"gemini", "google gemini":"gemini", "gemini":"gemini", "openai":"openai", "anthropic":"anthropic", "claude":"anthropic", "azure openai":"azure", "azure":"azure", "deepseek":"deepseek", "mistral":"mistral", "groq":"groq", "xai":"xai", "cohere":"cohere", "together":"together_ai", "together ai":"together_ai", "fireworks":"fireworks_ai", "perplexity":"perplexity" };
  const upstream = String(model || "").trim();
  if (!upstream) throw new Error("Model is required.");
  if (upstream.includes("/")) return upstream;
  const prefix = aliases[p] || p.replace(/[^a-z0-9_]/g, "");
  if (!prefix) throw new Error("Provider is required.");
  return prefix + "/" + upstream;
}
function slug(value) {
  return String(value || "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 48) || "offic8-model";
}
async function getModelRows(env) {
  const result = await liteRequest(env, "/model/info", {}, true);
  return Array.isArray(result) ? result : Array.isArray(result.data) ? result.data : Array.isArray(result.models) ? result.models : [];
}
function modelId(row) { return row.model_info?.id || row.id || row.model_id || ""; }
function modelAlias(row) { return row.model_name || row.model_info?.model_name || ""; }
function modelProvider(row) {
  const model = row.litellm_params?.model || "";
  return String(model).split("/")[0] || "Provider";
}
async function registryList(env) {
  const [models, assignments] = await Promise.all([
    getModelRows(env),
    env.DB.prepare("SELECT agent_id, model_name, fallback_model FROM offic8_agent_assignments").all()
  ]);
  const byModel = new Map();
  const add = (m, v) => { if (!m) return; if (!byModel.has(m)) byModel.set(m, []); byModel.get(m).push(v); };
  for (const a of assignments.results || []) { add(a.model_name, a.agent_id); add(a.fallback_model, a.agent_id + " (backup)"); }
  return models.map(row => ({
    id: modelId(row),
    alias: modelAlias(row),
    name: row.model_info?.description || modelAlias(row),
    provider: modelProvider(row),
    model: row.litellm_params?.model || "",
    agents: byModel.get(modelAlias(row)) || [],
    hasKey: Boolean(row.litellm_params?.api_key || row.litellm_params?.api_keyx),
    category: kindFromMode(row.model_info?.mode),
    mode: row.model_info?.mode || "chat",
    metadata: {}
  }));
}
async function agentModelList(env, agent) {
  const rows = (await env.DB.prepare("SELECT model_name, fallback_model FROM offic8_agent_assignments WHERE agent_id=?").bind(agent).all()).results || [];
  return [...new Set(rows.flatMap(r => [r.model_name, r.fallback_model]).filter(Boolean))];
}
async function setAssignment(env, agent, kind, model, fallback) {
  const now = new Date().toISOString();
  if (!model) {
    await env.DB.prepare("DELETE FROM offic8_agent_assignments WHERE agent_id=? AND kind=?").bind(agent, kind).run();
    if (kind === "chat") await env.DB.prepare("DELETE FROM offic8_agent_models WHERE agent_id=?").bind(agent).run();
  } else {
    const prev = await env.DB.prepare("SELECT fallback_model FROM offic8_agent_assignments WHERE agent_id=? AND kind=?").bind(agent, kind).first();
    const fb = fallback === undefined ? (prev?.fallback_model || null) : (fallback || null);
    await env.DB.prepare("INSERT INTO offic8_agent_assignments (agent_id,kind,model_name,fallback_model,updated_at) VALUES (?,?,?,?,?) ON CONFLICT(agent_id,kind) DO UPDATE SET model_name=excluded.model_name, fallback_model=excluded.fallback_model, updated_at=excluded.updated_at")
      .bind(agent, kind, model, fb === model ? null : fb, now).run();
    if (kind === "chat") await env.DB.prepare("INSERT INTO offic8_agent_models (agent_id, model_name, updated_at) VALUES (?, ?, ?) ON CONFLICT(agent_id) DO UPDATE SET model_name=excluded.model_name, updated_at=excluded.updated_at").bind(agent, model, now).run();
  }
  // keep the agent's virtual key allowed-model list in step
  const key = (await aiRoute(env)).mode === "gateway" ? null : await env.DB.prepare("SELECT key_enc FROM offic8_agent_keys WHERE agent_id=?").bind(agent).first();
  if (key) {
    const models = await agentModelList(env, agent);
    try {
      await liteRequest(env, "/key/update", { method: "POST", body: JSON.stringify({ key: await decryptText(env, key.key_enc), models }) }, true);
      await env.DB.prepare("UPDATE offic8_agent_keys SET models=?, updated_at=? WHERE agent_id=?").bind(JSON.stringify(models), now, agent).run();
    } catch (error) { return "Assignment saved, but the agent's key could not be updated: " + error.message; }
  }
  return null;
}
async function saveAssignments(env, agents, alias) {
  const valid = [...new Set((Array.isArray(agents) ? agents : []).filter(x => AGENTS.has(x)))];
  const batch = [];
  for (const agent of valid) batch.push(env.DB.prepare("INSERT INTO offic8_agent_models (agent_id, model_name, updated_at) VALUES (?, ?, ?) ON CONFLICT(agent_id) DO UPDATE SET model_name=excluded.model_name, updated_at=excluded.updated_at").bind(agent, alias, new Date().toISOString()));
  if (batch.length) await env.DB.batch(batch);
}
const historyTool = () => ({
  type: "function",
  function: {
    name: "read_chat_history",
    description: "Read saved OFFIC8 conversations between the user and agents. Use it to report on, summarise, or look up past chats.",
    parameters: {
      type: "object",
      properties: {
        agent_id: { type: "string", enum: ["all", ...AGENTS], description: "Which agent's conversations to read (including their agent-to-agent threads), or 'all'." },
        limit: { type: "integer", description: "Maximum number of most recent messages (1-200).", minimum: 1, maximum: 200 }
      },
      required: ["agent_id"],
      additionalProperties: false
    }
  }
});
function handoffTool(self) {
  return {
    type: "function",
    function: {
      name: "send_task_to_agent",
      description: "Hand work or a request to another OFFIC8 agent. This creates a real task in that agent's inbox, runs it on their model, and returns their actual result. Use this whenever the user asks you to tell, ask, or pass something to another agent.",
      parameters: {
        type: "object",
        properties: {
          agent_id: { type: "string", enum: [...AGENTS].filter(a => a !== self), description: "The agent who should receive the task." },
          title: { type: "string", description: "Short task title." },
          instructions: { type: "string", description: "Exactly what is being asked, including any context from the user." }
        },
        required: ["agent_id","title","instructions"],
        additionalProperties: false
      }
    }
  };
}
function routeViaSecretaryTool() {
  return { type: "function", function: { name: "route_via_secretary", description: "Send a request that is not your job to the Secretary, who chooses the right specialist, assigns it, and returns that specialist's actual result. Use it instead of attempting work outside your role.", parameters: { type: "object", properties: { request: { type: "string", description: "The user's full request, word for word, with any context." }, why: { type: "string", description: "One short line: why this is not your job." } }, required: ["request"], additionalProperties: false } } };
}
// A specialist received work that is not theirs: the Secretary decides who owns it and assigns it.
async function routeViaSecretary(env, fromAgent, args) {
  const request = String(args.request || "").trim().slice(0, 8000);
  if (!request) return { ok: false, error: "The request is empty." };
  const roster = [...AGENTS].filter(a => a !== "secretary").map(a => a + " — " + agentName(a) + ": " + agentRole(a)).join("\n");
  let pick;
  try {
    pick = (await agentJson(env, "secretary", "You are the OFFIC8 Secretary. You route work to the specialist who owns it. Never choose the agent who passed the request on unless nobody else can do it.",
      "The " + agentName(fromAgent) + " passed this request to you because it is not their job" + (args.why ? " (" + String(args.why).slice(0, 200) + ")" : "") + ":\n\n" + request + "\n\nSPECIALISTS:\n" + roster + "\n\nReply with JSON only: {\"agent_id\": one id from the list, \"title\": short task title, \"instructions\": complete instructions for that specialist, keeping every detail of the request}", 1500)).json;
  } catch (error) { return { ok: false, error: "The Secretary could not route it: " + String(error.message || error).slice(0, 200) }; }
  const target = String(pick.agent_id || "").trim().toLowerCase();
  if (!AGENTS.has(target) || target === "secretary") return { ok: false, error: "The Secretary could not pick a specialist." };
  if (target === fromAgent) return { ok: true, secretary_decision: "This is your job: the Secretary says you should do it yourself.", assigned_to: fromAgent };
  await postMessage(env, { kind: "direct", members: ["you", "secretary"], sender: "secretary", recipient: "you", text: "📋 " + agentName(fromAgent) + " passed me a request that isn't theirs. I assigned it to " + agentName(target) + ": " + String(pick.title || "").slice(0, 160) }).catch(() => {});
  const task = await runSpecialistTask(env, target, String(pick.title || "Routed request").slice(0, 180), String(pick.instructions || request).slice(0, 12000), null, { assignedBy: "secretary" });
  return { ok: Boolean(task.ok), routed_by: "secretary", assigned_to: target, assigned_to_name: agentName(target), task };
}
async function readChatHistory(env, agentId, limit) {
  await ensureTables(env);
  const n = Math.max(1, Math.min(200, Number(limit) || 100));
  const who = String(agentId || "all").toLowerCase();
  const q = AGENTS.has(who)
    ? env.DB.prepare("SELECT m.conversation_id,m.sender,m.text,m.created_at FROM offic8_messages m JOIN offic8_conversations c ON c.id=m.conversation_id WHERE c.members LIKE ? ORDER BY m.created_at DESC LIMIT ?").bind('%"' + who + '"%', n)
    : env.DB.prepare("SELECT conversation_id,sender,text,created_at FROM offic8_messages ORDER BY created_at DESC LIMIT ?").bind(n);
  const rows = ((await q.all()).results || []).reverse();
  const label = id => id === "broadcast" ? "broadcast to all agents" : id.startsWith("direct:") ? "user ↔ " + agentName(id.slice(7)) : id.startsWith("pair:") ? id.slice(5).split(":").map(agentName).join(" ↔ ") : id;
  let budget = 30000;
  const lines = [];
  for (const r of rows) {
    const line = "[" + r.created_at.slice(0, 16).replace("T", " ") + " UTC] (" + label(r.conversation_id) + ") " + agentName(r.sender) + ": " + String(r.text).slice(0, 600);
    if ((budget -= line.length) < 0) break;
    lines.push(line);
  }
  return { ok: true, agent: AGENTS.has(who) ? who : "all", count: lines.length, note: "Server records start when chat saving was enabled; anything older existed only in the user's browser unless imported.", messages: lines };
}
const MODEL_KINDS = ["chat", "image", "speech", "video", "document"];
const KIND_MODE = { chat: "chat", image: "image_generation", speech: "audio_speech", video: "video_generation", document: "chat" };
const kindFromMode = mode => ({ image_generation: "image", audio_speech: "speech", video_generation: "video" })[mode] || "chat";
async function aesKey(env) {
  if (!env.API_ENCRYPTION_KEY) throw new Error("API_ENCRYPTION_KEY is not set on the Worker, so per-agent keys cannot be stored securely.");
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(env.API_ENCRYPTION_KEY));
  return crypto.subtle.importKey("raw", digest, "AES-GCM", false, ["encrypt", "decrypt"]);
}
async function encryptText(env, text) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const data = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, await aesKey(env), new TextEncoder().encode(text)));
  return b64(iv) + "." + b64(data);
}
async function decryptText(env, value) {
  const [iv, data] = String(value).split(".");
  const un = s => Uint8Array.from(atob(s.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((s.length + 3) % 4)), c => c.charCodeAt(0));
  return new TextDecoder().decode(await crypto.subtle.decrypt({ name: "AES-GCM", iv: un(iv) }, await aesKey(env), un(data)));
}
async function agentRuntime(env, agent) {
  await ensureTables(env);
  const rows = (await env.DB.prepare("SELECT kind, model_name, fallback_model FROM offic8_agent_assignments WHERE agent_id=?").bind(agent).all()).results || [];
  const rt = { chat: [], image: [], speech: [], video: [], document: [], key: null, agent };
  for (const r of rows) if (rt[r.kind]) rt[r.kind] = [r.model_name, r.fallback_model].filter(Boolean);
  if (agent === "secretary") rt.contacts = (await phoneContacts(env).catch(() => ({ contacts: [] }))).contacts;
  const route = await aiRoute(env);
  if (route.mode === "gateway") {
    const acc = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='agent-access'").first();
    let off = {}; try { off = acc ? JSON.parse(acc.value) : {}; } catch {}
    if (off[agent] === false) throw new Error("API access for " + agentName(agent) + " is switched off in API Management.");
    return rt;
  }
  const k = await env.DB.prepare("SELECT key_enc, blocked FROM offic8_agent_keys WHERE agent_id=?").bind(agent).first();
  if (k) {
    if (k.blocked) throw new Error("API access for " + agentName(agent) + " is switched off in API Management.");
    try { rt.key = await decryptText(env, k.key_enc); } catch { rt.key = null; }
  }
  return rt;
}
// Try each model in order (primary, then backup); the result says which model answered.
async function withFallback(models, fn) {
  let last;
  for (const m of models) {
    try { return { value: await fn(m), model: m, usedFallback: m !== models[0] }; }
    catch (error) { last = error; if (error.gateway || /switched off/i.test(error.message)) break; }
  }
  throw last || new Error("No model is assigned.");
}
async function saveAgentFile(env, agent, bytes, name, type) {
  const id = crypto.randomUUID();
  await env.BUCKET.put("work-files/" + agent + "/" + id, bytes, { httpMetadata: { contentType: type || "application/octet-stream" }, customMetadata: { fileName: name, generatedBy: agent } });
  return { id, name, mime: type, size: bytes.byteLength, url: "/api/work-files/" + encodeURIComponent(agent) + "/" + id };
}
function mediaTools(rt) {
  const tools = [];
  if (rt.image.length) tools.push({ type: "function", function: { name: "generate_image", description: "Create an image from a text description. The image is saved to your files and shown to the user.", parameters: { type: "object", properties: { prompt: { type: "string", description: "Detailed description of the image." }, size: { type: "string", enum: ["1024x1024", "1536x1024", "1024x1536"] }, reference_images: { type: "array", items: { type: "string" }, description: "Optional: links (/api/work-files/...) of pictures the owner gave as a reference. The new image follows them; say in the prompt what to keep or change." } }, required: ["prompt"], additionalProperties: false } } });
  if (rt.speech.length) tools.push({ type: "function", function: { name: "generate_speech", description: "Turn text into spoken audio (voice-over, announcement, reading). The audio file is saved and shown to the user.", parameters: { type: "object", properties: { text: { type: "string", description: "Exactly what should be spoken." }, voice: { type: "string", description: "Optional voice name, e.g. Kore, Puck, Charon, Aoede." } }, required: ["text"], additionalProperties: false } } });
  if (rt.video.length) tools.push({ type: "function", function: { name: "generate_video", description: "Start generating a short video clip from a description. It takes a few minutes; the finished video is posted to the user's chat automatically.", parameters: { type: "object", properties: { prompt: { type: "string", description: "Detailed description of the video." } }, required: ["prompt"], additionalProperties: false } } });
  return tools;
}
async function agentVoice(env, agent) {
  try {
    const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='agent-bios'").first();
    const bios = row ? JSON.parse(row.value) : {};
    return String(bios?.[agent]?.voiceId || bios?.[agent]?.gemini || "").trim() || "Kore";
  } catch { return "Kore"; }
}
async function runMediaTool(env, agent, rt, name, args) {
  const route = await aiRoute(env);
  if (route.mode === "gateway") return gwMediaTool(env, agent, rt, name, args, route);
  const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, "-");
  if (name === "generate_image") {
    const prompt = String(args.prompt || "").trim().slice(0, 4000);
    if (!prompt) return { ok: false, error: "A prompt is required." };
    const r = await withFallback(rt.image, m => liteRequest(env, "/images/generations", { method: "POST", body: JSON.stringify({ model: m, prompt, n: 1, ...(args.size ? { size: args.size } : {}) }) }, false, rt.key));
    const item = r.value?.data?.[0] || {};
    let bytes, type = "image/png";
    if (item.b64_json) bytes = b64ToBytes(item.b64_json);
    else if (item.url && /^data:/.test(item.url)) { const [meta, data] = item.url.split(","); type = meta.slice(5).split(";")[0] || type; bytes = b64ToBytes(data); }
    else if (item.url) { const res = await fetch(item.url); if (!res.ok) throw new Error("Could not download the generated image."); type = res.headers.get("content-type") || type; bytes = new Uint8Array(await res.arrayBuffer()); }
    else return { ok: false, error: "The image model returned no image." };
    const file = await saveAgentFile(env, agent, bytes, "image-" + stamp + "." + (type.split("/")[1] || "png").replace("jpeg", "jpg"), type);
    return { ok: true, attachment: { kind: "image", ...file, caption: prompt.slice(0, 120) }, model: r.model, used_backup_model: r.usedFallback };
  }
  if (name === "generate_speech") {
    const text = String(args.text || "").trim().slice(0, 4000);
    if (!text) return { ok: false, error: "Text is required." };
    const voice = String(args.voice || "").trim() || await agentVoice(env, agent);
    const r = await withFallback(rt.speech, m => liteRequest(env, "/audio/speech", { method: "POST", body: JSON.stringify({ model: m, input: text, voice }) }, false, rt.key, true));
    const type = (r.value.headers.get("content-type") || "audio/mpeg").split(";")[0];
    const bytes = new Uint8Array(await r.value.arrayBuffer());
    if (!bytes.byteLength) return { ok: false, error: "The speech model returned no audio." };
    const ext = /wav/.test(type) ? "wav" : /ogg|opus/.test(type) ? "ogg" : /pcm|L16/.test(type) ? "pcm" : "mp3";
    const file = await saveAgentFile(env, agent, bytes, "speech-" + stamp + "." + ext, type);
    return { ok: true, attachment: { kind: "audio", ...file, caption: text.slice(0, 120) }, model: r.model, used_backup_model: r.usedFallback };
  }
  if (name === "generate_video") {
    const prompt = String(args.prompt || "").trim().slice(0, 4000);
    if (!prompt) return { ok: false, error: "A prompt is required." };
    const r = await withFallback(rt.video, m => liteRequest(env, "/videos", { method: "POST", body: JSON.stringify({ model: m, prompt }) }, false, rt.key));
    const providerId = r.value?.id;
    if (!providerId) return { ok: false, error: "The video model did not return a job ID." };
    const id = crypto.randomUUID(), now = new Date().toISOString();
    await env.DB.prepare("INSERT INTO offic8_media_jobs (id,agent_id,provider_id,model,prompt,status,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?)").bind(id, agent, String(providerId), r.model, prompt, "processing", now, now).run();
    return { ok: true, status: "started", job_id: id, message: "Video generation started. It usually takes a few minutes; the finished clip will be posted in the user's chat automatically.", model: r.model };
  }
  return { ok: false, error: "Unknown OFFIC8 tool." };
}
async function mediaJobsApi(request, env, url) {
  await ensureTables(env);
  const rows = (await env.DB.prepare("SELECT * FROM offic8_media_jobs WHERE status='processing' ORDER BY created_at LIMIT 3").all()).results || [];
  const out = [];
  for (const job of rows) {
    try {
      if (job.provider_id.startsWith("gw:")) {
        const r = await gwPollVideo(env, job);
        if (r.status === "completed") {
          const file = await saveAgentFile(env, job.agent_id, r.bytes, "video-" + job.created_at.slice(0, 16).replace(/[:T]/g, "-") + ".mp4", r.type);
          await env.DB.prepare("UPDATE offic8_media_jobs SET status='completed', file_url=?, updated_at=? WHERE id=?").bind(file.url, new Date().toISOString(), job.id).run();
          await postMessage(env, { kind: "direct", members: ["you", job.agent_id], sender: job.agent_id, recipient: "you", text: "🎬 Your video is ready: " + job.prompt.slice(0, 200), attachments: [{ kind: "video", ...file }] });
        } else if (r.status === "failed") {
          await env.DB.prepare("UPDATE offic8_media_jobs SET status='failed', error=?, updated_at=? WHERE id=?").bind(r.error.slice(0, 500), new Date().toISOString(), job.id).run();
          await postMessage(env, { kind: "direct", members: ["you", job.agent_id], sender: job.agent_id, recipient: "you", text: "⚠️ The video could not be generated: " + r.error.slice(0, 300) });
        }
        out.push({ id: job.id, status: r.status });
        continue;
      }
      let rt; try { rt = await agentRuntime(env, job.agent_id); } catch { rt = { key: null }; }
      const status = await liteRequest(env, "/videos/" + encodeURIComponent(job.provider_id), {}, false, rt.key);
      const st = String(status?.status || "").toLowerCase();
      if (st === "completed" || st === "succeeded") {
        const res = await liteRequest(env, "/videos/" + encodeURIComponent(job.provider_id) + "/content", {}, false, rt.key, true);
        const type = (res.headers.get("content-type") || "video/mp4").split(";")[0];
        const file = await saveAgentFile(env, job.agent_id, new Uint8Array(await res.arrayBuffer()), "video-" + job.created_at.slice(0, 16).replace(/[:T]/g, "-") + ".mp4", type);
        await env.DB.prepare("UPDATE offic8_media_jobs SET status='completed', file_url=?, updated_at=? WHERE id=?").bind(file.url, new Date().toISOString(), job.id).run();
        await postMessage(env, { kind: "direct", members: ["you", job.agent_id], sender: job.agent_id, recipient: "you", text: "🎬 Your video is ready: " + job.prompt.slice(0, 200), attachments: [{ kind: "video", ...file }] });
        out.push({ id: job.id, status: "completed" });
      } else if (st === "failed" || st === "error" || st === "cancelled") {
        const err = String(status?.error?.message || status?.error || "Video generation failed.").slice(0, 500);
        await env.DB.prepare("UPDATE offic8_media_jobs SET status='failed', error=?, updated_at=? WHERE id=?").bind(err, new Date().toISOString(), job.id).run();
        await postMessage(env, { kind: "direct", members: ["you", job.agent_id], sender: job.agent_id, recipient: "you", text: "⚠️ The video could not be generated: " + err });
        out.push({ id: job.id, status: "failed" });
      } else out.push({ id: job.id, status: st || "processing" });
    } catch (error) { out.push({ id: job.id, status: "processing", note: String(error.message).slice(0, 200) }); }
  }
  const pending = (await env.DB.prepare("SELECT COUNT(*) AS n FROM offic8_media_jobs WHERE status='processing'").first())?.n || 0;
  return json({ pending, jobs: out });
}
// ===== Cloudflare AI Gateway route (provider keys stored in the gateway, BYOK) =====
const GW_PROVIDERS = {
  groq: { label: "Groq", chat: "groq/chat/completions" },
  "google-ai-studio": { label: "Google AI Studio (Gemini)", chat: "compat/chat/completions", prefix: "google-ai-studio/" },
  openai: { label: "OpenAI", chat: "openai/chat/completions" },
  anthropic: { label: "Anthropic", chat: "anthropic/v1/chat/completions" }
};
let routeCache = null, routeAt = 0;
async function aiRoute(env, fresh = false) {
  if (!fresh && routeCache && Date.now() - routeAt < 10000) return routeCache;
  await ensureTables(env);
  const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='ai-route'").first();
  let v = {}; try { v = row ? JSON.parse(row.value) : {}; } catch {}
  routeCache = { mode: v.mode === "gateway" ? "gateway" : "litellm", accountId: String(v.accountId || ""), gatewayId: String(v.gatewayId || "") };
  routeAt = Date.now();
  return routeCache;
}
function b64ToBytes(s) {
  if (globalThis.Buffer) return new Uint8Array(globalThis.Buffer.from(s, "base64"));
  const bin = atob(s), out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
function pcmToWav(pcm, rate = 24000) {
  const h = new DataView(new ArrayBuffer(44)), w = (o, t) => { for (let i = 0; i < 4; i++) h.setUint8(o + i, t.charCodeAt(i)); };
  w(0, "RIFF"); h.setUint32(4, 36 + pcm.byteLength, true); w(8, "WAVE"); w(12, "fmt "); h.setUint32(16, 16, true); h.setUint16(20, 1, true); h.setUint16(22, 1, true);
  h.setUint32(24, rate, true); h.setUint32(28, rate * 2, true); h.setUint16(32, 2, true); h.setUint16(34, 16, true); w(36, "data"); h.setUint32(40, pcm.byteLength, true);
  const out = new Uint8Array(44 + pcm.byteLength); out.set(new Uint8Array(h.buffer), 0); out.set(pcm, 44); return out;
}
// Per-agent provider keys: AI Gateway stored keys (BYOK) under an alias, e.g. the Secretary's own Groq and
// Gemini keys under "secretary". Setting "byok-aliases" = { agent: alias }. Default keys are the fallback.
let byokCache = null, byokAt = 0;
async function byokAliases(env) {
  if (byokCache && Date.now() - byokAt < 30000) return byokCache;
  try { const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='byok-aliases'").first(); byokCache = row ? JSON.parse(row.value) || {} : {}; } catch { byokCache = byokCache || {}; }
  byokAt = Date.now();
  return byokCache;
}
async function gwFetch(env, route, path, opts = {}) {
  if (opts.agent && !opts.noAlias && /^(groq|google-ai-studio)\//.test(path)) {
    const al = (await byokAliases(env))[opts.agent];
    if (al) {
      try { const r = await gwFetchOnce(env, route, path, { ...opts, retries: Math.min(2, opts.retries ?? 3), headers: { ...(opts.headers || {}), "cf-aig-byok-alias": al } }); await noteKeyUse(env, opts.agent, path, al); return r; }
      catch (error) { if (error.gateway && /rejected the request/.test(error.message)) throw error; console.warn("Key '" + al + "' failed for " + opts.agent + ", using the default key:", String(error.message).slice(0, 160)); }
    }
  }
  const r = await gwFetchOnce(env, route, path, opts);
  if (opts.agent && /^(groq|google-ai-studio)\//.test(path) && (await byokAliases(env))[opts.agent]) await noteKeyUse(env, opts.agent, path, "default");
  return r;
}
// Which stored key an agent's last Groq / Gemini request used (names only), shown at /api/ai/keys-used.
const keyUseSeen = new Map();
async function noteKeyUse(env, agent, path, alias) {
  const provider = path.split("/")[0], k = agent + "|" + provider;
  if (keyUseSeen.get(k) === alias) return;
  keyUseSeen.set(k, alias);
  const cur = await getSetting(env, "byok-last", {}, true) || {};
  cur[k] = { alias, at: new Date().toISOString() };
  await putSetting(env, "byok-last", cur).catch(() => {});
}
async function gwFetchOnce(env, route, path, { method = "POST", body, agent = "", raw = false, timeout = 25000, headers: extraHeaders = null, retries = 3 } = {}) {
  if (!route.accountId || !route.gatewayId) throw Object.assign(new Error("AI Gateway is not configured: add your Cloudflare account ID and gateway name in API Management."), { gateway: true });
  if (!env.CF_AIG_TOKEN) throw Object.assign(new Error("The CF_AIG_TOKEN secret is not set on the offic8 Worker (Settings > Variables and Secrets)."), { gateway: true });
  const url = path.startsWith("https://") ? path : (env.AIG_BASE_URL || "https://gateway.ai.cloudflare.com/v1/") + encodeURIComponent(route.accountId) + "/" + encodeURIComponent(route.gatewayId) + "/" + path;
  const headers = { "cf-aig-authorization": "Bearer " + env.CF_AIG_TOKEN };
  const isForm = typeof FormData !== "undefined" && body instanceof FormData;
  if (body !== undefined && !isForm) headers["content-type"] = "application/json";
  if (agent) headers["cf-aig-metadata"] = JSON.stringify({ app: "offic8", agent });
  if (extraHeaders) Object.assign(headers, extraHeaders);
  let last;
  for (let attempt = 0; attempt < retries; attempt++) {
    if (attempt) await new Promise(r => setTimeout(r, attempt * 1500));
    let res;
    try { res = await fetch(url, { method, headers, body: body === undefined ? undefined : (isForm || typeof body === "string" ? body : JSON.stringify(body)), signal: AbortSignal.timeout(timeout) }); }
    catch (error) { last = Object.assign(new Error("Could not reach Cloudflare AI Gateway: " + String(error?.message || error).slice(0, 200)), { gateway: true }); continue; }
    await recordAiUsage(env, path, body, res).catch(() => {});
    if (res.ok) return raw ? res : res.json();
    const data = await res.json().catch(() => ({}));
    const msg = String(data?.error?.message || data?.error?.[0]?.message || data?.[0]?.error?.message || data?.errors?.[0]?.message || data?.message || ("AI Gateway request failed (" + res.status + ")")).slice(0, 500);
    last = new Error(res.status === 401 && /gateway|cf-aig|unauthori/i.test(msg) ? "AI Gateway rejected the request (check CF_AIG_TOKEN and that the gateway is authenticated): " + msg : msg);
    if (res.status === 401 || res.status === 403) { last.gateway = true; break; }
    if (![429, 500, 502, 503, 504].includes(res.status)) break;
  }
  throw last;
}
const gwModelCache = new Map();
async function gwModel(env, alias) {
  const hit = gwModelCache.get(alias);
  if (hit && Date.now() - hit.at < 15000) return hit.m;
  const m = await env.DB.prepare("SELECT alias,name,kind,provider,model FROM offic8_models WHERE alias=?").bind(alias).first();
  if (m) gwModelCache.set(alias, { m, at: Date.now() });
  if (!m) throw new Error("Model '" + alias + "' is not registered for the AI Gateway route. Add it in API Management.");
  return m;
}
async function modelChat(env, alias, payload, auth = {}) {
  const route = await aiRoute(env);
  if (route.mode !== "gateway") return liteRequest(env, "/chat/completions", { method: "POST", body: JSON.stringify({ ...payload, model: alias }) }, false, auth.key || null);
  const m = await gwModel(env, alias);
  const p = GW_PROVIDERS[m.provider];
  if (!p) throw new Error("Provider '" + m.provider + "' is not supported on the AI Gateway route.");
  let data;
  // The gateway's shared /compat endpoint ignores key aliases; an agent with its own Gemini key talks to
  // Google's OpenAI-style endpoint instead (and falls back to /compat).
  if (m.provider === "google-ai-studio" && auth.agent && (await byokAliases(env))[auth.agent]) {
    try { data = await gwFetch(env, route, "google-ai-studio/v1beta/openai/chat/completions", { body: { ...payload, model: m.model }, agent: auth.agent }); }
    catch (error) { console.warn("Gemini OpenAI-style endpoint failed, using /compat:", String(error.message).slice(0, 160)); }
  }
  if (!data) data = await gwFetch(env, route, p.chat, { body: { ...payload, model: (p.prefix || "") + m.model }, agent: auth.agent || "" });
  if (data && !data.model) data.model = alias;
  return data;
}
async function gwMediaTool(env, agent, rt, name, args, route) {
  const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, "-");
  const list = name === "generate_image" ? rt.image : name === "generate_speech" ? rt.speech : rt.video;
  const r = await withFallback(list, async alias => {
    const m = await gwModel(env, alias);
    const g = "google-ai-studio/v1beta/models/" + encodeURIComponent(m.model);
    if (name === "generate_image") {
      const prompt = String(args.prompt || "").trim().slice(0, 4000);
      if (!prompt) throw new Error("A prompt is required.");
      if (m.provider === "openai") { const d = await gwFetch(env, route, "openai/images/generations", { body: { model: m.model, prompt, n: 1, ...(args.size ? { size: args.size } : {}) }, agent, timeout: 90000 }); const b = d?.data?.[0]?.b64_json; if (!b) throw new Error("The image model returned no image."); return { bytes: b64ToBytes(b), type: "image/png", caption: prompt }; }
      if (m.provider !== "google-ai-studio") throw new Error("Image generation on the gateway route supports Google AI Studio and OpenAI models.");
      if (/imagen/i.test(m.model)) { const d = await gwFetch(env, route, g + ":predict", { body: { instances: [{ prompt }], parameters: { sampleCount: 1 } }, agent, timeout: 90000 }); const p = d?.predictions?.[0]; if (!p?.bytesBase64Encoded) throw new Error("The image model returned no image" + (d?.predictions ? "" : " (it may have been blocked by safety filters)") + "."); return { bytes: b64ToBytes(p.bytesBase64Encoded), type: p.mimeType || "image/png", caption: prompt }; }
      const refs = await referenceImageParts(env, args.reference_images);
      const d = await gwFetch(env, route, g + ":generateContent", { body: { contents: [{ parts: [...refs, { text: (refs.length ? "Use the attached picture" + (refs.length > 1 ? "s" : "") + " as the reference. " : "") + prompt }] }], generationConfig: { responseModalities: ["TEXT", "IMAGE"] } }, agent, timeout: 90000 });
      const part = (d?.candidates?.[0]?.content?.parts || []).find(x => x.inlineData || x.inline_data); const inl = part?.inlineData || part?.inline_data;
      if (!inl?.data) throw new Error("The image model returned no image.");
      return { bytes: b64ToBytes(inl.data), type: inl.mimeType || inl.mime_type || "image/png", caption: prompt };
    }
    if (name === "generate_speech") {
      const text = String(args.text || "").trim().slice(0, 4000);
      if (!text) throw new Error("Text is required.");
      const voice = String(args.voice || "").trim() || await agentVoice(env, agent);
      if (m.provider === "openai") { const res = await gwFetch(env, route, "openai/audio/speech", { body: { model: m.model, input: text, voice: voice.toLowerCase() }, agent, raw: true, timeout: 60000 }); return { bytes: new Uint8Array(await res.arrayBuffer()), type: (res.headers.get("content-type") || "audio/mpeg").split(";")[0], caption: text }; }
      const d = await gwFetch(env, route, g + ":generateContent", { body: { contents: [{ parts: [{ text }] }], generationConfig: { responseModalities: ["AUDIO"], speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } } } }, agent, timeout: 60000 });
      const part = (d?.candidates?.[0]?.content?.parts || []).find(x => x.inlineData || x.inline_data); const inl = part?.inlineData || part?.inline_data;
      if (!inl?.data) throw new Error("The speech model returned no audio.");
      const mime = String(inl.mimeType || inl.mime_type || ""), rate = +(mime.match(/rate=(\d+)/)?.[1] || 24000), bytes = b64ToBytes(inl.data);
      return /L16|pcm/i.test(mime) || !mime ? { bytes: pcmToWav(bytes, rate), type: "audio/wav", caption: text } : { bytes, type: mime.split(";")[0], caption: text };
    }
    const prompt = String(args.prompt || "").trim().slice(0, 4000);
    if (!prompt) throw new Error("A prompt is required.");
    if (m.provider !== "google-ai-studio") throw new Error("Video generation on the gateway route supports Google Veo models.");
    const d = await gwFetch(env, route, g + ":predictLongRunning", { body: { instances: [{ prompt }] }, agent });
    if (!d?.name) throw new Error("The video model did not return a job.");
    return { job: d.name, model: alias, prompt };
  });
  const v = r.value;
  if (v.job) {
    const id = crypto.randomUUID(), now = new Date().toISOString();
    await env.DB.prepare("INSERT INTO offic8_media_jobs (id,agent_id,provider_id,model,prompt,status,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?)").bind(id, agent, "gw:" + v.job, r.model, v.prompt, "processing", now, now).run();
    return { ok: true, status: "started", job_id: id, message: "Video generation started. It usually takes a few minutes; the finished clip will be posted in the user's chat automatically.", model: r.model };
  }
  const ext = (v.type.split("/")[1] || "bin").replace("jpeg", "jpg").replace("mpeg", "mp3");
  const file = await saveAgentFile(env, agent, v.bytes, (name === "generate_image" ? "image-" : "speech-") + stamp + "." + ext, v.type);
  return { ok: true, attachment: { kind: name === "generate_image" ? "image" : "audio", ...file, caption: v.caption.slice(0, 120) }, model: r.model, used_backup_model: r.usedFallback };
}
async function gwPollVideo(env, job) {
  const route = await aiRoute(env);
  const op = await gwFetch(env, route, "google-ai-studio/v1beta/" + job.provider_id.slice(3), { method: "GET", agent: job.agent_id });
  if (!op?.done) return { status: "processing" };
  if (op.error) return { status: "failed", error: String(op.error.message || "Video generation failed.") };
  const uri = op?.response?.generateVideoResponse?.generatedSamples?.[0]?.video?.uri || op?.response?.generatedVideos?.[0]?.video?.uri;
  if (!uri) return { status: "failed", error: "The video finished but no file was returned (it may have been blocked by safety filters)." };
  const path = uri.replace(/^https:\/\/generativelanguage\.googleapis\.com\//, "google-ai-studio/");
  const res = await gwFetch(env, route, path, { method: "GET", agent: job.agent_id, raw: true, timeout: 120000 });
  return { status: "completed", bytes: new Uint8Array(await res.arrayBuffer()), type: (res.headers.get("content-type") || "video/mp4").split(";")[0] };
}
// Turn tool-call history into plain messages (in place) so a different provider can continue the conversation.
function flattenToolHistory(messages) {
  const names = {};
  for (let i = 0; i < messages.length; i++) {
    const m = messages[i];
    if (m.role === "assistant" && Array.isArray(m.tool_calls)) {
      for (const c of m.tool_calls) names[c.id] = c.function?.name || "tool";
      messages[i] = { role: "assistant", content: ((m.content ? m.content + "\n" : "") + "I used: " + m.tool_calls.map(c => (c.function?.name || "tool") + "(" + String(c.function?.arguments || "").slice(0, 400) + ")").join(", ")).trim() };
    } else if (m.role === "tool") {
      messages[i] = { role: "user", content: "[Result of " + (names[m.tool_call_id] || "tool") + "]: " + String(m.content || "").slice(0, 3000) };
    }
  }
}
async function runModelWithTools(env, models, messages, tools, onTool, temperature = 0.4, maxRounds = 2, key = null) {
  const list = Array.isArray(models) ? models.filter(Boolean) : [models];
  const auth = key && typeof key === "object" ? { key: key.key || null, agent: key.agent || "" } : { key, agent: "" };
  let result, active = null;
  const toolOutcomes = [];
  const call = async payloadBase => {
    if (active) {
      try { return await modelChat(env, active, payloadBase, auth); }
      catch (error) {
        const text = String(error.message || "");
        // 1) Short rate-limit waits ("try again in 16.5s"): wait and retry the same model, so the conversation format stays intact.
        const wait = Number(text.match(/try again in ([\d.]+)\s*s/i)?.[1] || 0);
        if (wait > 0 && wait <= 25 && !error.gateway) {
          await new Promise(r => setTimeout(r, Math.ceil(wait * 1000) + 500));
          try { return await modelChat(env, active, payloadBase, auth); } catch {}
        }
        // 2) Otherwise switch to the backup model. Earlier tool steps are rewritten as plain text, because
        // providers reject each other's tool-call history (e.g. Gemini requires its own thought signatures).
        const rest = list.filter(m => m !== active);
        if (!rest.length || error.gateway || !/rate.?limit|429|too many requests|tokens per minute|overloaded|unavailable|timed? ?out|5\d\d/i.test(text)) throw error;
        flattenToolHistory(payloadBase.messages);
        const r = await withFallback(rest, m => modelChat(env, m, payloadBase, auth));
        active = r.model;
        return r.value;
      }
    }
    const r = await withFallback(list, m => modelChat(env, m, payloadBase, auth));
    active = r.model;
    return r.value;
  };
  for (let round = 0; round <= maxRounds; round++) {
    const payload = { messages, temperature, stream: false };
    // Keep the registered tools available on every model turn. Removing them
    // on the final turn caused some models to emit a tool call while the
    // provider treated tool_choice as none, rejecting the whole chat request.
    if (tools.length) { payload.tools = tools; payload.tool_choice = "auto"; }
    result = await call(payload);
    const msg = result?.choices?.[0]?.message;
    const calls = tools.length && Array.isArray(msg?.tool_calls) ? msg.tool_calls : [];
    if (!calls.length) break;
    messages.push({ role: "assistant", content: msg.content || null, tool_calls: calls });
    for (const toolCall of calls) {
      let args = {};
      try { args = JSON.parse(toolCall.function?.arguments || "{}"); } catch {}
      let out;
      try { out = await onTool(toolCall.function?.name, args); } catch (error) { out = { ok: false, error: String(error?.message || error).slice(0, 500) }; }
      toolOutcomes.push({ name: toolCall.function?.name || "tool", out });
      messages.push({ role: "tool", tool_call_id: toolCall.id, content: JSON.stringify(out) });
    }
    // If the model keeps requesting tools at the iteration limit, don't make
    // another request with no tool definitions. Return a truthful summary of
    // the actions already executed instead of losing the user's message.
    if (round === maxRounds && result?.choices?.[0]?.message) {
      const failures = toolOutcomes.filter(x => x.out?.ok === false);
      const files = toolOutcomes.map(x => x.out?.attachment?.name).filter(Boolean);
      const summary = failures.length
        ? "Some requested actions could not be completed: " + failures.map(x => String(x.out.error || "Tool failed")).join("; ")
        : files.length
          ? "Done! I made " + (files.length === 1 ? "the file" : files.length + " files") + " for you (attached)" + (toolOutcomes.some(x => x.out?.status === "awaiting_approval") ? " and it's waiting for your OK." : ".")
          : toolOutcomes.some(x => x.out?.status === "awaiting_approval") ? "Done! It's waiting for your OK." : "I ran out of steps before finishing. What I did: " + [...new Set(toolOutcomes.map(x => x.name))].join(", ") + ". Run the task again to finish it.";
      const existing = String(msg.content || "").trim();
      result.choices[0].message.content = [existing, summary].filter(Boolean).join("\n\n");
      delete result.choices[0].message.tool_calls;
    }
  }
  if (result) result.offic8_model = active;
  return result;
}
async function recordHandoff(env, from, to, title, instructions, reply, taskId) {
  if (from === "you" || !AGENTS.has(from)) return;
  try {
    const t0 = Date.now();
    await postMessage(env, { kind: "pair", members: [from, to], sender: from, recipient: to, text: "📋 Task: " + title + "\n\n" + String(instructions).slice(0, 4000), taskId, at: new Date(t0).toISOString() });
    await postMessage(env, { kind: "pair", members: [from, to], sender: to, recipient: from, text: String(reply).slice(0, 8000), taskId, at: new Date(t0 + 1).toISOString() });
  } catch (error) { console.error("Could not record handoff", error?.message); }
}
async function runSpecialistTask(env, agentId, title, instructions, parentId = null, opts = {}) {
  return withActivity(env, String(agentId || "").trim().toLowerCase(), "on a task", () => runSpecialistTaskRun(env, agentId, title, instructions, parentId, opts));
}
async function runSpecialistTaskRun(env, agentId, title, instructions, parentId = null, opts = {}) {
  const agent = String(agentId || "").trim().toLowerCase();
  const assignedBy = opts.assignedBy === "you" || AGENTS.has(opts.assignedBy) ? opts.assignedBy : "secretary";
  if (!AGENTS.has(agent)) return { ok: false, error: "Unknown agent." };
  if (agent === assignedBy) return { ok: false, error: "An agent cannot assign a task to itself." };
  const referenceText = typeof opts.referenceText === "string" ? opts.referenceText : "";
  const cleanTitle = String(title || "").trim().slice(0, 180);
  const cleanInstructions = String(instructions || "").trim().slice(0, 12000);
  if (!cleanTitle || !cleanInstructions) return { ok: false, error: "A task title and clear instructions are required." };
  const id = crypto.randomUUID();
  const now = new Date().toISOString();
  await env.DB.prepare("INSERT INTO offic8_tasks (id,parent_id,assigned_by,agent_id,title,instructions,status,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?)")
    .bind(id, parentId, assignedBy, agent, cleanTitle, cleanInstructions, "queued", now, now).run();
  try {
    const rt = await agentRuntime(env, agent);
    if (!rt.chat.length) throw new Error("No AI model is assigned to " + agent + ". Assign its model in Settings > API Management.");
    const assigned = { model_name: rt.chat[0] };
    const taskFiles = [];
    await env.DB.prepare("UPDATE offic8_tasks SET status='in_progress', updated_at=? WHERE id=?").bind(new Date().toISOString(), id).run();
    const role = agentRole(agent);
    const taskMessages = [
      { role: "system", content: "You are the OFFIC8 " + agent + " specialist. Your responsibility is " + role + ". Complete the assigned task yourself, using only capabilities actually available in this chat. Do not claim to have used tools, accessed files, published content, or completed external actions unless that happened. If information is missing, state the limitation and provide the best useful result. Return a clear, usable deliverable and list any blockers. If the task asks you to call, phone or speak to the owner, do it with the call_user tool (a voice message in your voice on the owner's Telegram) and report that you did; never write a call script instead." + (rt?.document?.length ? " If the task is to improve, rewrite, beautify, convert or rename a document (a file from the reference material or one the owner describes), deliver the finished file with the create_document tool, using a clear new file name and the same file type unless asked otherwise; do not only paste the text." : "") },
      { role: "user", content: "ASSIGNED TASK: " + cleanTitle + "\n\nINSTRUCTIONS:\n" + cleanInstructions + (referenceText ? "\n\nREFERENCE MATERIAL PROVIDED BY " + (assignedBy === "you" ? "THE USER" : assignedBy.toUpperCase()) + ":\n" + referenceText : "") + "\n\nComplete this task now and return your actual work." }
    ];
    if (agent === "secretary") taskMessages[0].content += " You can read saved user-agent conversations with the read_chat_history tool; use it for any report or summary about chats.";
    taskMessages[0].content += await buildAgentContext(env, agent, rt);
    if (assignedBy !== "you") taskMessages[1].content = "This task was assigned by the " + assignedBy + " agent.\n\n" + taskMessages[1].content;
    const taskTools = [...(agent === "secretary" ? [historyTool()] : []), ...mediaTools(rt), ...extraTools(env, rt)].filter(t => !(opts.noFacebook && NO_FACEBOOK_TOOLS.has(t.function.name)));
    if (opts.noFacebook) taskMessages[0].content += " This task came from the OFFIC8 Go app: Facebook posting and publishing are not available for it.";
    const result = await runModelWithTools(env, rt.chat, taskMessages, taskTools, async (name, args) => {
      if (opts.noFacebook && NO_FACEBOOK_TOOLS.has(name)) return { ok: false, error: "Not available for tasks from the OFFIC8 Go app." };
      if (name === "read_chat_history") return readChatHistory(env, args.agent_id, args.limit);
      const extra = await extraToolCall(env, agent, rt, name, args, taskFiles); if (extra) return extra;
      if (/^generate_/.test(name)) { const out = await runMediaTool(env, agent, rt, name, args); if (out.attachment) taskFiles.push(out.attachment); return out; }
      return { ok: false, error: "Unknown OFFIC8 tool." };
    }, 0.3, 6, rt);
    const answer = result?.choices?.[0]?.message?.content;
    if (typeof answer !== "string" || !answer.trim()) throw new Error("The specialist model returned an empty response.");
    const output = (answer.trim() + (taskFiles.length ? "\n\nGenerated files (also in " + agentName(agent) + "'s Files tab):\n" + taskFiles.map(f => "- " + f.name + ": " + f.url).join("\n") : "")).slice(0, 20000);
    const finishedAt = new Date().toISOString();
    await env.DB.prepare("UPDATE offic8_tasks SET status='completed', result=?, error=NULL, updated_at=?, completed_at=? WHERE id=?")
      .bind(output, finishedAt, finishedAt, id).run();
    await recordHandoff(env, assignedBy, agent, cleanTitle, cleanInstructions, output, id);
    return { ok: true, task_id: id, agent_id: agent, title: cleanTitle, status: "completed", result: output, files: taskFiles, model: result.offic8_model || assigned.model_name };
  } catch (error) {
    const message = String(error?.message || error || "Task execution failed.").slice(0, 1000);
    const failedAt = new Date().toISOString();
    await env.DB.prepare("UPDATE offic8_tasks SET status='failed', error=?, updated_at=?, completed_at=? WHERE id=?")
      .bind(message, failedAt, failedAt, id).run();
    await recordHandoff(env, assignedBy, agent, cleanTitle, cleanInstructions, "⚠️ Could not complete this task: " + message, id);
    return { ok: false, task_id: id, agent_id: agent, title: cleanTitle, status: "failed", error: message };
  }
}
// ---------- Reading uploaded files (Word, Excel, PowerPoint, PDF, images) as text ----------
async function inflateRaw(bytes) {
  const ds = new DecompressionStream("deflate-raw");
  const out = new Response(new Blob([bytes]).stream().pipeThrough(ds));
  return new Uint8Array(await out.arrayBuffer());
}
async function unzipEntries(bytes, want) {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), dec = new TextDecoder(), out = {};
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error("Not a valid Office file (zip).");
  let p = dv.getUint32(eocd + 16, true);
  const count = dv.getUint16(eocd + 10, true);
  for (let n = 0; n < count && dv.getUint32(p, true) === 0x02014b50; n++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
    p += 46 + nlen + xlen + clen;
    if (!want(name)) continue;
    const start = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), data = bytes.subarray(start, start + csize);
    out[name] = dec.decode(method === 8 ? await inflateRaw(data) : data);
  }
  return out;
}
const xmlText = s => String(s).replace(/<[^>]+>/g, "").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, "&");
async function officeText(bytes, ext) {
  if (ext === "docx") {
    const f = await unzipEntries(bytes, n => n === "word/document.xml");
    const x = f["word/document.xml"] || "";
    return xmlText(x.replace(/<\/w:p>\s*<\/w:tc>/g, "</w:tc>").replace(/<w:tab\/>/g, "\t").replace(/<w:br[^>]*\/>/g, "\n").replace(/<\/w:p>/g, "\n").replace(/<\/w:tc>/g, " | ").replace(/ \| <\/w:tr>/g, "\n").replace(/<\/w:tr>/g, "\n")).replace(/\n{3,}/g, "\n\n").trim();
  }
  if (ext === "pptx") {
    const f = await unzipEntries(bytes, n => /^ppt\/slides\/slide\d+\.xml$/.test(n));
    return Object.keys(f).sort((a, b) => Number(a.match(/\d+/)[0]) - Number(b.match(/\d+/)[0])).map((k, i) => "Slide " + (i + 1) + ":\n" + xmlText(f[k].replace(/<\/a:p>/g, "\n")).trim()).join("\n\n");
  }
  if (ext === "xlsx") {
    const f = await unzipEntries(bytes, n => n === "xl/sharedStrings.xml" || /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
    const shared = [...(f["xl/sharedStrings.xml"] || "").matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => xmlText(m[1]));
    return Object.keys(f).filter(k => k.includes("worksheets")).sort().map((k, i) => "Sheet " + (i + 1) + ":\n" + [...f[k].matchAll(/<row[^>]*>([\s\S]*?)<\/row>/g)].map(r => [...r[1].matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)].map(c => { const t = (c[1].match(/t="(\w+)"/) || [])[1], v = ((c[2] || "").match(/<v>([\s\S]*?)<\/v>/) || [])[1]; return t === "s" ? shared[Number(v)] ?? "" : t === "inlineStr" ? xmlText(c[2] || "") : xmlText(v ?? ""); }).join("\t")).join("\n")).join("\n\n");
  }
  return "";
}
// PDFs and images: Gemini reads them natively (through the AI Gateway). Returns "" when no Gemini model is set up.
async function geminiReadFile(env, agent, bytes, type, name) {
  const route = await aiRoute(env);
  if (route.mode !== "gateway" || bytes.byteLength > 15 * 1024 * 1024) return "";
  const row = await env.DB.prepare("SELECT model FROM offic8_models WHERE provider='google-ai-studio' AND kind='chat' ORDER BY (alias='universal-1') DESC, alias LIMIT 1").first();
  if (!row) throw new Error("To read PDFs and pictures, add a Gemini chat model in API Management.");
  let b64 = ""; for (let i = 0; i < bytes.length; i += 0x8000) b64 += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  const d = await gwFetch(env, route, "google-ai-studio/v1beta/models/" + encodeURIComponent(row.model) + ":generateContent", { agent, timeout: 90000, retries: 2, body: { contents: [{ parts: [
    { inline_data: { mime_type: type, data: btoa(b64) } },
    { text: "Transcribe this file (" + name + ") into plain text, completely and faithfully, keeping its structure (headings, lists, tables as rows with | between cells). For pictures or photos, describe them briefly in [brackets]. Do not summarise and do not add comments." }
  ] }], generationConfig: { temperature: 0 } } });
  const text = (d?.candidates?.[0]?.content?.parts || []).map(p => p.text || "").join("").trim();
  if (!text) throw new Error("Gemini returned no text (" + (d?.candidates?.[0]?.finishReason || d?.promptFeedback?.blockReason || "empty") + ").");
  return text;
}
async function fileAsText(env, agent, bytes, name, type) {
  const ext = (String(name).split(".").pop() || "").toLowerCase();
  if (["xlsx", "xlsm"].includes(ext)) return workbookText(await readWorkbook(bytes, name, { maxRows: 3000, maxCols: 60 }), 40000);
  if (["docx", "pptx"].includes(ext)) return officeText(bytes, ext);
  if (type === "application/pdf" || ext === "pdf" || /^image\/(png|jpe?g|webp|heic|heif)$/.test(type)) return geminiReadFile(env, agent, bytes, type === "application/octet-stream" || !type ? "application/pdf" : type, name);
  return "";
}
const TEXT_FILE_RE = /\.(txt|md|markdown|csv|tsv|json|xml|html?|css|js|mjs|ts|py|sql|yaml|yml|log|ini|toml)$/i;
// Files sent with a phone (/m) message: [{url:"/api/work-files/<agent>/<id>", role:"input"|"reference"}].
// Returns the hidden context (links + readable text) and the attachments shown on the owner's message.
async function messageFilesContext(env, agent, list) {
  const parts = [], att = []; let budget = 16000;
  // Zips are unpacked first: each file inside becomes its own file (same role).
  const flat = [], zipNotes = [];
  for (const f of (Array.isArray(list) ? list : []).slice(0, 8)) {
    const m = String(f?.url || "").match(/^\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})$/i);
    if (!m) { flat.push(f); continue; }
    const ids = await expandZipIds(env, m[1], [m[2]], zipNotes);
    for (const id of ids) flat.push({ ...f, url: "/api/work-files/" + m[1] + "/" + id });
  }
  if (zipNotes.length) parts.push("ZIP FILES UNPACKED BY OFFIC8: " + zipNotes.join("; "));
  for (const f of flat.slice(0, 30)) {
    const m = String(f?.url || "").match(/^\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})$/i);
    if (!m) continue;
    const obj = await env.BUCKET.get("work-files/" + m[1] + "/" + m[2]);
    if (!obj) continue;
    const ref = f.role === "reference", name = obj.customMetadata?.fileName || m[2], type = obj.httpMetadata?.contentType || "", link = "/api/work-files/" + m[1] + "/" + m[2];
    const img = /^image\//.test(type);
    att.push({ kind: img ? "image" : /^audio\//.test(type) ? "audio" : /^video\//.test(type) ? "video" : "file", id: m[2], name, mime: type, size: obj.size, url: link, ...(ref ? { role: "reference" } : {}) });
    let body = "";
    if (budget > 500 && obj.size < 25 * 1024 * 1024 && !/^(audio|video)\//.test(type)) {
      try { body = type.startsWith("text/") || TEXT_FILE_RE.test(name) ? await obj.text() : await fileAsText(env, agent, new Uint8Array(await obj.arrayBuffer()), name, type); }
      catch (error) { body = "(could not read it: " + String(error.message || error).slice(0, 120) + ")"; }
    }
    const cut = String(body || "").slice(0, budget); budget -= cut.length;
    const how = ref && WORKBOOK_RE.test(name)
      ? " — data workbook: to merge workbooks into one use consolidate_workbooks with all their links; for a report use make_workbook_report"
      : ref
      ? (img ? " — REFERENCE PICTURE: when you make a picture, call generate_image with reference_images:[\"" + link + "\"] and describe what to keep from it (style, subject, layout, colours); when you hand picture work to a specialist, include this link and say it is the reference"
             : " — REFERENCE FILE: model the output on it (same sections and their order, headings, layout, tables/charts, tone and length), filling it with the new content")
      : (/\.(xlsx|xlsm|csv)$/i.test(name) ? " — data workbook: to merge workbooks into one use consolidate_workbooks; for exact numbers use make_workbook_report with this link" : img ? " — picture sent to work on" : "");
    parts.push("--- " + (ref ? "REFERENCE" : "FILE") + ": " + name + " (" + link + ")" + how + " ---" + (cut ? "\n" + cut + (cut.length < String(body).length ? "\n…(shortened)" : "") : ""));
  }
  if (!parts.length) return { context: "", att };
  const hasRef = att.some(a => a.role === "reference"), hasData = att.some(a => a.role !== "reference");
  return { att, context: "FILES SENT WITH THIS MESSAGE (saved in your Files):\n" + parts.join("\n\n") + (hasRef && hasData ? "\n\nThe owner sent material to work on AND a reference: make the output from the material, shaped like the reference. For a report from a workbook in the reference's layout: take the exact numbers (make_workbook_report or the workbook text above), then build the file with create_document following the reference's sections, tables and charts." : "") };
}
// Reference pictures for generate_image (Gemini image models take them as input images).
async function referenceImageParts(env, list) {
  const out = [];
  for (const u of (Array.isArray(list) ? list : [list]).slice(0, 3)) {
    const m = String(u || "").match(/\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})/i);
    if (!m) continue;
    const obj = await env.BUCKET.get("work-files/" + m[1] + "/" + m[2]);
    const type = obj?.httpMetadata?.contentType || "";
    if (!obj || !/^image\/(png|jpe?g|webp|heic|heif)$/.test(type) || obj.size > 7 * 1024 * 1024) continue;
    out.push({ inlineData: { mimeType: type, data: u8ToB64(new Uint8Array(await obj.arrayBuffer())) } });
  }
  return out;
}
async function createTaskApi(request, env) {
  let body; try { body = await request.json(); } catch { return json({ error: "Request body must be valid JSON." }, 400); }
  const agent = String(body.agent || "").trim().toLowerCase();
  if (!AGENTS.has(agent)) return json({ error: "Unknown agent." }, 400);
  const title = String(body.title || "").trim();
  let instructions = String(body.instructions || "").trim();
  if (!title || title.length > 180) return json({ error: "A task title of up to 180 characters is required." }, 400);
  if (!instructions || instructions.length > 12000) return json({ error: "Instructions are required (up to 12,000 characters)." }, 400);
  await ensureTables(env);
  const zipNotes = [];
  const ids = (await expandZipIds(env, agent, Array.isArray(body.file_ids) ? body.file_ids.map(String).filter(x => /^[0-9a-f-]{36}$/i.test(x)).slice(0, 8) : [], zipNotes)).slice(0, 30);
  if (zipNotes.length) instructions = (instructions + "\n\nZIP FILES UNPACKED BY OFFIC8: " + zipNotes.join("; ")).slice(0, 12000);
  const prefix = "work-files/" + agent + "/";
  const names = [], parts = [], readLog = [];
  let budget = 60000;
  for (const fid of ids) {
    const object = await env.BUCKET.get(prefix + fid);
    if (!object) continue;
    const name = object.customMetadata?.fileName || fid;
    const type = object.httpMetadata?.contentType || "";
    names.push(name + " (" + "/api/work-files/" + agent + "/" + fid + ")");
    const isText = type.startsWith("text/") || /json|xml|csv|javascript|yaml/.test(type) || TEXT_FILE_RE.test(name);
    if (isText && budget > 0) {
      const text = (await object.text()).slice(0, Math.min(40000, budget));
      budget -= text.length;
      parts.push("--- FILE: " + name + " ---\n" + text);
    } else {
      let text = "";
      try { text = budget > 0 ? await fileAsText(env, agent, new Uint8Array(await object.arrayBuffer()), name, type) : ""; }
      catch (error) { text = ""; readLog.push({ name, error: String(error.message).slice(0, 300) }); parts.push("--- FILE: " + name + " --- Could not read it: " + String(error.message).slice(0, 200)); }
      if (text) readLog.push({ name, chars: text.length });
      if (text) {
        text = text.slice(0, Math.min(40000, budget)); budget -= text.length;
        parts.push("--- FILE: " + name + " (" + (type || "file") + ", converted to text by OFFIC8; the original file is kept in your files) ---\n" + text);
      } else if (!parts.some(x => x.startsWith("--- FILE: " + name + " ---"))) parts.push("--- FILE: " + name + " (" + (type || "binary") + ") --- This file type cannot be read; only its name is available.");
    }
  }
  if (names.length) instructions = (instructions + "\n\nReference files: " + names.join(", ")).slice(0, 12000);
  const workbookCount = names.filter(n => WORKBOOK_RE.test(n.replace(/ \(\/api\/.*\)$/, ""))).length;
  const askTxt = title + " " + instructions, fileNames = names.map(n => n.replace(/ \(\/api\/.*\)$/, ""));
  const hasDocx = fileNames.some(n => /\.docx$/i.test(n)), hasScan = fileNames.some(n => /\.(pdf|png|jpe?g|webp)$/i.test(n));
  const docHint = workbookCount >= 2 && /compar|differen|pagkakaiba|ihambing|what changed|new and removed|vs\b/i.test(askTxt) ? "compare_workbooks (old file first, new file second)"
    : (hasDocx || workbookCount) && /mail ?merge|template|fill (in|out)|letter|notice|transmittal|per (row|business)|for each|bawat/i.test(askTxt) && !/consolidat|combin/i.test(askTxt) ? "mail_merge (the .docx template with {{Column}} placeholders, and the workbook)"
    : workbookCount && /check|clean|duplicate|error|mali|linis|ayusin ang mali|validate/i.test(askTxt) ? "check_workbook"
    : workbookCount && /edit|sort|add (a )?column|delete|remove|replace|rename|update|fill blank|split|ayusin|baguhin/i.test(askTxt) && !/consolidat|combin|merge/i.test(askTxt) ? "edit_workbook"
    : hasScan && /excel|spreadsheet|table|encode|i-?encode|type (it|this) (in|into)/i.test(askTxt) ? "extract_table" : "";
  if (docHint) {
    instructions = (instructions + "\n\nDELIVERABLE: use the " + docHint + " tool on the reference files (it works on the real file; do not retype the data), then reply with what was done.").slice(0, 12500);
  } else if (workbookCount && /consolidat|combin|merge|pagsam|isahin|pagsasama|into one|in one (sheet|file|workbook)|one sheet|iisang/i.test(title + " " + instructions)) {
    instructions = (instructions + "\n\nDELIVERABLE: call consolidate_workbooks with ALL the workbook links from the reference list (one call, every file) to make the merged .xlsx, then reply with what went in. Do not retype the data yourself.").slice(0, 12500);
  } else if (workbookCount && /report|summar|analy|breakdown|chart|insight|dashboard|ulat/i.test(title + " " + instructions)) {
    instructions = (instructions + "\n\nDELIVERABLE: call make_workbook_report with the workbook's link from the reference list to produce the PDF report (exact numbers and charts), then reply with the key findings.").slice(0, 12500);
  } else if (names.length && /improv|beautif|rewrit|redesign|polish|format|convert|renam|edit|update|fix/i.test(title + " " + instructions)) {
    const rtDoc = await agentRuntime(env, agent).catch(() => null);
    if (rtDoc?.document?.length) instructions = (instructions + "\n\nDELIVERABLE: call the create_document tool to make the finished, improved file (same file type as the original unless asked otherwise, with a clear new file name, e.g. Name_Role_Resume_2026). Then reply with a short list of what you changed.").slice(0, 12500);
  }
  const result = await runSpecialistTask(env, agent, title, instructions, null, { assignedBy: "you", referenceText: parts.join("\n\n") });
  // Started from the portable app: link the task (and its files) to that phone's chat.
  const thread = String(body.thread || "");
  if (PORTABLE_THREAD_RE.test(thread)) {
    const conv = "m:" + agent + ":" + thread;
    if (result.task_id) await rememberThreadTasks(env, conv, [result.task_id]);
    const files = (result.files || []).filter(f => f?.url);
    await postMessage(env, { kind: "direct", members: ["you", agent], sender: agent, recipient: "you", text: (result.ok ? "📋 Task done: " : "⚠ Task failed: ") + title + (files.length ? "" : "\n\n" + String(result.result || result.error || "").slice(0, 1500)), attachments: files.length ? files : null, conv }).catch(() => {});
  }
  if (readLog.length) result.files_read = readLog;
  return json(result, result.ok ? 200 : (result.task_id ? 200 : 400));
}
async function inboxApi(request, env, url) {
  await ensureTables(env);
  const agent = String(url.searchParams.get("agent") || "").trim().toLowerCase();
  if (agent && !AGENTS.has(agent)) return json({ error: "Unknown agent." }, 400);
  const sql = "SELECT id,parent_id,assigned_by,agent_id,title,instructions,status,result,error,created_at,updated_at,completed_at FROM offic8_tasks " +
    (agent ? "WHERE agent_id=? " : "") + "ORDER BY created_at DESC LIMIT 100";
  const query = env.DB.prepare(sql);
  const data = agent ? await query.bind(agent).all() : await query.all();
  return json(data.results || []);
}
// ---------- Common replies get a voice ----------
// Short replies an agent gives again and again are counted; from the 3rd time on they are spoken.
// The voice is made once and cached in R2 (speakReply), so repeats cost nothing.
const COMMON_REPLY_VOICE_AFTER = 3;
let commonRepliesReady = false;
async function commonReply(env, agent, reply) {
  try {
    const norm = String(reply || "").toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();
    if (!norm || norm.length > 240) return false;
    if (!commonRepliesReady) { await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_common_replies (agent_id TEXT NOT NULL, norm TEXT NOT NULL, text TEXT NOT NULL, count INTEGER NOT NULL DEFAULT 0, last_at TEXT, PRIMARY KEY (agent_id, norm))").run(); commonRepliesReady = true; }
    const row = await env.DB.prepare("INSERT INTO offic8_common_replies (agent_id, norm, text, count, last_at) VALUES (?,?,?,1,?) ON CONFLICT(agent_id, norm) DO UPDATE SET count = count + 1, text = excluded.text, last_at = excluded.last_at RETURNING count").bind(agent, norm, String(reply).trim().slice(0, 600), new Date().toISOString()).first();
    return Number(row?.count || 0) >= COMMON_REPLY_VOICE_AFTER;
  } catch (error) { console.error("common reply count failed", String(error?.message || error)); return false; }
}
// ===== Office activity: who is really working right now (read by the office map every few seconds) =====
// One small row per agent; a counter so overlapping jobs (a chat that runs a task) stay "working" until all finish.
// Rows older than 15 minutes are treated as finished in case a job crashed before clearing itself.
let activityReady = false;
const ACTIVITY_STALE = 15 * 60000;
async function activityTable(env) {
  if (activityReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_activity (agent TEXT PRIMARY KEY, busy INTEGER NOT NULL DEFAULT 0, label TEXT, started INTEGER NOT NULL DEFAULT 0)").run();
  activityReady = true;
}
async function activityMark(env, agent, label, delta) {
  try {
    await activityTable(env);
    const now = Date.now();
    if (delta > 0) await env.DB.prepare("INSERT INTO offic8_activity (agent,busy,label,started) VALUES (?,1,?,?) ON CONFLICT(agent) DO UPDATE SET busy=CASE WHEN offic8_activity.started<? THEN 1 ELSE offic8_activity.busy+1 END, label=excluded.label, started=excluded.started").bind(agent, label, now, now - ACTIVITY_STALE).run();
    else await env.DB.prepare("UPDATE offic8_activity SET busy=MAX(busy-1,0) WHERE agent=?").bind(agent).run();
  } catch (error) { console.error("Office activity not recorded", String(error?.message || error)); }
}
async function withActivity(env, agent, label, fn) {
  const on = AGENTS.has(agent);
  if (on) await activityMark(env, agent, label, 1);
  try { return await fn(); } finally { if (on) await activityMark(env, agent, label, -1); }
}
// GET /api/office/activity → { working: [{ agent, label, since }] }. Labels are generic (no task titles); reads at most one row per agent.
async function officeActivityApi(env) {
  try {
    await activityTable(env);
    const rows = (await env.DB.prepare("SELECT agent,label,started FROM offic8_activity WHERE busy>0 AND started>?").bind(Date.now() - ACTIVITY_STALE).all()).results || [];
    return json({ working: rows.map(r => ({ agent: r.agent, label: r.label || "working", since: r.started })), now: Date.now() });
  } catch (error) { return json({ working: [], error: "Activity unavailable." }); }
}

// ===== Office stories: daily episodes, saved live chats, and their voices made bit by bit =====
// Kinds: "work" (long-running office stories, collaboration, disagreements, discoveries, shared projects),
// "social" (friendships, humour, small talk, coffee breaks), "visitor" (one agent walks over to another's place),
// and "live" (a desk chat the AI improvised live; saved here so it can be voiced and replayed later).
// Places say where it is staged on the map: "desk" (everyone gathers at the last agent's desk), "cafe",
// "meeting" (meeting room) or "chief" (guest chairs in front of the Secretary).
const SCENE_KINDS = ["work", "social", "visitor"], SCENE_PLACES = ["desk", "cafe", "meeting", "chief"];
let scenesReady = false;
async function scenesTable(env) {
  if (scenesReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_scenes (id TEXT PRIMARY KEY, day TEXT NOT NULL, kind TEXT NOT NULL, place TEXT NOT NULL, agents TEXT NOT NULL, lines TEXT NOT NULL, voiced TEXT NOT NULL, pending INTEGER NOT NULL, summary TEXT, created_at INTEGER NOT NULL, title TEXT, win TEXT)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_scenes_day ON offic8_scenes(day, created_at)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_scenes_pending ON offic8_scenes(pending, day)").run();
  scenesReady = true;
}
async function saveScene(env, { day, kind, place, agents, lines, summary, at = Date.now(), id = crypto.randomUUID(), title = null, win = null }) {
  await scenesTable(env);
  await env.DB.prepare("INSERT OR REPLACE INTO offic8_scenes (id,day,kind,place,agents,lines,voiced,pending,summary,created_at,title,win) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)")
    .bind(id, day, kind, place, JSON.stringify(agents), JSON.stringify(lines), JSON.stringify(lines.map(() => 0)), lines.length, summary || null, at, title, win).run();
  return id;
}
// ---- The scripted chatter library (assets/chatter/*.json): recurring office scenes, used after today's episode ----
// Loaded into offic8_scenes once per version (day "library", id "lib:<scene id>") so its voices are made bit by bit too.
// A scene whose lines change gets fresh voices; unchanged scenes keep theirs.
const CHATTER_FILES = { work: "work_chatter.json", social: "social_chatter.json", visitor: "visitor_chatter.json" };
const CHATTER_NAMES = { "analyst": "analyst", "inspector": "inspector", "developer": "developer", "architect": "architect", "social media": "social", "transcription": "transcriptionist", "transcriptionist": "transcriptionist", "secretary": "secretary", "business manager": "health", "barista": "barista" };
const CHATTER_PLACES = { main_workspace: "workspace", coffee_area: "cafe", secretary_office: "chief", meeting_room: "meeting" };
async function loadChatterLibrary(env) {
  if (!env.ASSETS) return false;
  const files = {};
  for (const [kind, f] of Object.entries(CHATTER_FILES)) { const r = await env.ASSETS.fetch(new Request("https://assets.local/assets/chatter/" + f)); if (!r.ok) return false; files[kind] = await r.json(); }
  const ver = Object.values(files).map(d => d.version || "").join("|") + "|" + Object.values(files).reduce((n, d) => n + (d.scenes || []).length, 0);
  const st = await getSetting(env, "chatter-library", {}, true) || {};
  if (st.ver === ver) return false;
  await scenesTable(env);
  let n = 0;
  for (const [kind, d] of Object.entries(files)) for (const s of d.scenes || []) {
    const agents = [...new Set((s.participants || []).map(p => CHATTER_NAMES[String(p).toLowerCase()]).filter(Boolean))];
    const lines = (s.dialogue || []).map(([who, text]) => ({ agent: CHATTER_NAMES[String(who).toLowerCase()], text: String(text || "").replace(/\s+/g, " ").trim().slice(0, 200) })).filter(l => l.agent && l.text);
    for (const l of lines) if (!agents.includes(l.agent)) agents.push(l.agent);
    if (agents.length < 2 || lines.length < 2) continue;
    const id = "lib:" + String(s.id).slice(0, 60), old = await env.DB.prepare("SELECT lines FROM offic8_scenes WHERE id=?").bind(id).first();
    if (old && old.lines === JSON.stringify(lines)) continue;
    await saveScene(env, { id, day: "library", kind, place: CHATTER_PLACES[s.location] || "workspace", agents, lines, summary: String(s.story || "").slice(0, 300), title: String(s.title || s.id).slice(0, 120), win: String(s.time || "Anytime"), at: n++ });
  }
  await putSetting(env, "chatter-library", { ver, at: new Date().toISOString() });
  return true;
}
// One scene from the model, checked: known agents, 2–3 of them, 3–8 lines spoken only by them, a valid place.
function cleanScene(s, known) {
  const agents = [...new Set((Array.isArray(s?.agents) ? s.agents : []).map(a => String(a || "").toLowerCase()))].filter(a => known.has(a)).slice(0, 3);
  if (agents.length < 2) return null;
  const lines = (Array.isArray(s.lines) ? s.lines : []).map(l => ({ agent: String(l?.agent || "").toLowerCase(), text: String(l?.text || "").replace(/\s+/g, " ").trim().slice(0, 180) }))
    .filter(l => agents.includes(l.agent) && l.text).slice(0, 8);
  if (lines.length < 3) return null;
  const kind = SCENE_KINDS.includes(s.kind) ? s.kind : "social";
  let place = SCENE_PLACES.includes(s.place) ? s.place : kind === "social" ? "cafe" : "desk";
  if (place === "chief" && !agents.includes("secretary")) place = "desk";
  return { kind, place, agents, lines, summary: String(s.summary || "").slice(0, 300) };
}
async function storyContext(env, day) {
  const people = [];
  for (const ag of AGENTS) {
    const bio = await agentBio(env, ag);
    const tasks = (await env.DB.prepare("SELECT title,status FROM offic8_tasks WHERE agent_id=? ORDER BY created_at DESC LIMIT 2").bind(ag).all()).results || [];
    let learned = [];
    try { learned = (await env.DB.prepare("SELECT title FROM offic8_knowledge WHERE agent_id=? AND status='accepted' ORDER BY created_at DESC LIMIT 1").bind(ag).all()).results || []; } catch {}
    people.push("- " + ag + " (" + agentName(ag) + ", " + String(agentRole(ag)).slice(0, 120) + "). Personality: " + String(bio.personality || DEFAULT_PERSONALITY[ag] || "friendly").slice(0, 300) +
      (tasks.length ? " Recent work: " + tasks.map(t => "\"" + String(t.title).slice(0, 80) + "\" (" + t.status + ")").join("; ") + "." : "") +
      (learned.length ? " Recently learned: " + String(learned[0].title).slice(0, 80) + "." : ""));
  }
  const live = (await env.DB.prepare("SELECT agents,summary FROM offic8_scenes WHERE kind='live' AND summary IS NOT NULL ORDER BY created_at DESC LIMIT 6").all()).results || [];
  const before = (await env.DB.prepare("SELECT day,kind,agents,summary FROM offic8_scenes WHERE day<? AND kind!='live' AND summary IS NOT NULL ORDER BY day DESC, created_at DESC LIMIT 12").bind(day).all()).results || [];
  return { people, live, before };
}
// Once a day (from 5 AM Philippine time) the Secretary's model writes the day's episode, continuing the story arcs.
async function writeDailyEpisode(env, day) {
  await scenesTable(env);
  const state = await getSetting(env, "office-story", {}, true) || {};
  if (state.day === day) return false;
  if (await env.DB.prepare("SELECT 1 AS x FROM offic8_scenes WHERE day=? AND kind!='live' LIMIT 1").bind(day).first()) { await putSetting(env, "office-story", { ...state, day, writing: 0 }); return false; }
  if ((state.writing && Date.now() - state.writing < 10 * 60000) || (state.failedAt && Date.now() - state.failedAt < 30 * 60000)) return false;
  await putSetting(env, "office-story", { ...state, writing: Date.now() });
  try {
    const { people, live, before } = await storyContext(env, day);
    const arcs = Array.isArray(state.arcs) ? state.arcs.slice(0, 6) : [];
    const system = "You are the story writer for OFFIC8, an office of AI agents who work for the owner (they call the owner 'boss'). Write TODAY's episode of their office life: short scenes the agents will act out on the office map, so the office feels alive. " +
      "Scene kinds: \"work\" (long-running office stories: collaboration, friendly disagreements, discoveries, shared projects), \"social\" (friendships, humour, small talk, coffee breaks, office life), \"visitor\" (one agent walks over to another's desk or department to ask, share, interrupt or help). " +
      "Places: \"desk\" (everyone gathers at the LAST agent's desk), \"cafe\" (Jhaim's Café / pantry), \"meeting\" (meeting room), \"chief\" (guest chairs in front of the Secretary; only if the secretary is in the scene). " +
      "Stay true to each personality, keep it warm and workplace-appropriate, continue the open story arcs and follow up on earlier events and live chats (notice the new day). Only mention real work that is listed; never invent results, numbers, clients or private details. " +
      "Each line under 20 words. Answer with JSON: {\"arcs\":[{\"title\":\"...\",\"agents\":[\"id\"],\"summary\":\"where this story stands now\",\"status\":\"open|closed\"}], \"scenes\":[{\"kind\":\"work|social|visitor\",\"place\":\"desk|cafe|meeting|chief\",\"agents\":[\"id\",\"id\"],\"lines\":[{\"agent\":\"id\",\"text\":\"...\"}],\"summary\":\"one sentence\"}]}. " +
      "Write 10 to 12 scenes (about 4 work, 4 social, 3 visitor), 2–3 agents each, 3–6 lines each, spread across all agents. Keep 2–5 open arcs: continue some, close one when it's resolved, start a new one now and then.";
    const user = "Today: " + phTime(Date.now()) + " (Philippine time), date " + day + ".\n\nThe agents:\n" + people.join("\n") +
      "\n\nOpen story arcs:\n" + (arcs.length ? arcs.map(a => "- " + a.title + " (" + (a.agents || []).join(", ") + "): " + a.summary).join("\n") : "- none yet: start two or three") +
      "\n\nEarlier scenes:\n" + (before.length ? before.map(b => "- " + b.day + " [" + b.kind + "] " + b.summary).join("\n") : "- none, this is the first day") +
      "\n\nRecent live desk chats:\n" + (live.length ? live.map(l => "- " + JSON.parse(l.agents).join(" & ") + ": " + l.summary).join("\n") : "- none");
    const lib = (await env.DB.prepare("SELECT title FROM offic8_scenes WHERE day='library' ORDER BY created_at LIMIT 60").all()).results || [];
    const userFull = user + (lib.length ? "\n\nThe office also has scripted everyday scenes (don't repeat these; write new moments in the same spirit): " + lib.map(l => l.title).join("; ") : "");
    const out = await agentTextRun(env, "secretary", system, userFull, 7000, 0.9);
    const data = parseJsonLoose(out.text);
    const known = new Set(AGENTS);
    const scenes = (Array.isArray(data?.scenes) ? data.scenes : []).map(s => cleanScene(s, known)).filter(Boolean).slice(0, 14);
    if (scenes.length < 3) throw new Error("The episode had too few usable scenes.");
    const t0 = Date.now();
    for (let i = 0; i < scenes.length; i++) await saveScene(env, { day, ...scenes[i], at: t0 + i });
    const newArcs = (Array.isArray(data.arcs) ? data.arcs : []).filter(a => a && a.title && a.status !== "closed")
      .map(a => ({ title: String(a.title).slice(0, 80), agents: (Array.isArray(a.agents) ? a.agents : []).map(String).filter(x => known.has(x)).slice(0, 4), summary: String(a.summary || "").slice(0, 300) })).slice(0, 6);
    await putSetting(env, "office-story", { day, arcs: newArcs.length ? newArcs : arcs, writing: 0, scenes: scenes.length, at: new Date().toISOString() });
    return true;
  } catch (error) {
    console.error("Daily episode failed", String(error?.message || error));
    await putSetting(env, "office-story", { ...state, writing: 0, failedAt: Date.now(), lastError: String(error?.message || error).slice(0, 200) });
    return false;
  }
}

// Office TTS is rate-limited per minute. Gemini limits vary by model and account tier,
// so OFFICE_VOICE_GEMINI_RPM is configurable (conservative default: 1); 429 responses trigger cooldown.
const OFFICE_VOICE_GEMINI_RPM_DEFAULT = 1;
const pacificDay = (ms = Date.now()) => new Date(ms).toLocaleDateString("en-CA", { timeZone: PH_TZ });
async function nextRoutineLine(env, done) {
  for (const agent of Object.keys(ROUTINE_SPEAKERS)) {
    if (!AGENTS.has(agent)) continue;
    for (const g of ROUTINE_SPEAKERS[agent]) for (let i = 0; i < ROUTINE_LINES[g].length; i++) { const k = agent + "|" + g + "." + i; if (!done[k]) return { k, agent, text: ROUTINE_LINES[g][i] }; }
  }
  return null;
}
async function officeVoiceTick(env) {
  const day = pacificDay();
  let st = await getSetting(env, "office-voice-day", {}, true) || {};
  if (st.day !== day) st = { day, used: 0, gem: 0, stop: false };
  const dailyLimit = Math.max(1, Math.min(500, Number(env.OFFICE_VOICE_DAILY_LIMIT || 100)));
  if (st.stop || (st.used || 0) >= dailyLimit || (st.idleUntil && Date.now() < st.idleUntil)) return;
  await scenesTable(env);
  const today = phParts().date;
  // Drain the complete preloaded library before any daily episode, routine, or saved conversation.
  let scene = await env.DB.prepare("SELECT id,lines,voiced FROM offic8_scenes WHERE day='library' AND pending>0 ORDER BY created_at LIMIT 1").first();
  let job = null;
  const sig = officeVoiceEngine(env), rv = await getSetting(env, "routine-voiced", {}, true) || {};
  const done = rv.sig === sig ? (rv.done || {}) : {};
  if (!scene) {
    scene = await env.DB.prepare("SELECT id,lines,voiced FROM offic8_scenes WHERE pending>0 AND day=? AND kind!='live' ORDER BY created_at LIMIT 1").bind(today).first();
  }
  if (!scene) { const r = await nextRoutineLine(env, done); if (r) job = { routine: r }; }
  // Local Ollama desk chats are text-only. Exclude both new records (not mirrored below) and
  // historical scene mirrors whose exact dialogue is still present in the Ollama-only table.
  if (!scene && !job) {
    await ollamaDeskChatTable(env);
    scene = await env.DB.prepare("SELECT s.id,s.lines,s.voiced FROM offic8_scenes s WHERE s.pending>0 AND NOT EXISTS (SELECT 1 FROM offic8_ollama_desk_chats o WHERE o.lines=s.lines) ORDER BY (s.day='library') DESC,s.day DESC,s.created_at LIMIT 1").first();
  }
  if (scene) { const lines = JSON.parse(scene.lines), voiced = JSON.parse(scene.voiced), i = voiced.findIndex(v => !v); if (i >= 0) job = { scene, lines, voiced, i, agent: lines[i].agent, text: lines[i].text }; }
  if (!job) { await putSetting(env, "office-voice-day", { ...st, idleUntil: Date.now() + 10 * 60000 }); return; }
  const agent = job.routine ? job.routine.agent : job.agent, text = job.routine ? job.routine.text : job.text;
  let mark = 1;
  try {
    const a = await speakReply(env, agent, text, { max: 200, allowGemini: true, officeQueue: true });
    if (!a.cached) { st.used = (st.used || 0) + 1; if (a.engine === "gemini") st.gem = (st.gem || 0) + 1; }
  } catch (error) {
    const msg = String(error?.message || error);
    if (/429|quota|exhaust|rate.?limit|RESOURCE_EXHAUSTED/i.test(msg)) {
      st.stop = false;
      st.idleUntil = Date.now() + 60000;
      st.reason = msg.slice(0, 160);
      await putSetting(env, "office-voice-day", st);
      return;
    }
    console.error("Office voice failed; leaving line pending for retry", msg); st.idleUntil = Date.now() + 5 * 60000; mark = 0;
  }
  st.idleUntil = 0;
  await putSetting(env, "office-voice-day", st);
  if (job.routine) { done[job.routine.k] = mark; await putSetting(env, "routine-voiced", { sig, done }); return; }
  job.voiced[job.i] = mark;
  await env.DB.prepare("UPDATE offic8_scenes SET voiced=?, pending=? WHERE id=?").bind(JSON.stringify(job.voiced), job.voiced.filter(v => !v).length, job.scene.id).run();
}
// Runs from the minute cron: today's episode (once), then one voice clip.
async function officeStoryTick(env) {
  const now = phParts();
  if (now.minute % 10 === 0) await loadChatterLibrary(env).catch(error => console.error("Chatter library failed", String(error?.message || error)));
  if (now.hour >= 5) await writeDailyEpisode(env, now.date).catch(error => console.error("Episode writer failed", String(error?.message || error)));
  // Pace speech generation to one clip every ten minutes; never chase speed.
  if (now.minute % 10 !== 0) return;
  await officeVoiceTick(env).catch(error => console.error("Office voice tick failed", String(error?.message || error)));
}
// GET /api/office/scenes → today's episode, the scripted library (with time windows), and up to 20 earlier fully voiced scenes.
// GET /api/office/scene-voice?id=&i= → that line's voice, only if it was already made (never makes one here).
function sceneOut(r) { return { id: r.id, day: r.day, kind: r.kind, place: r.place, agents: JSON.parse(r.agents), lines: JSON.parse(r.lines), voiced: JSON.parse(r.voiced).map(v => v === 1), ...(r.title ? { title: r.title } : {}), ...(r.win ? { time: r.win } : {}) }; }
async function officeScenesApi(env, url) {
  await scenesTable(env);
  if (url.pathname === "/api/office/scene-voice") {
    const r = await env.DB.prepare("SELECT lines,voiced FROM offic8_scenes WHERE id=?").bind(String(url.searchParams.get("id") || "")).first();
    const i = Number(url.searchParams.get("i") || -1), lines = r ? JSON.parse(r.lines) : [], voiced = r ? JSON.parse(r.voiced) : [];
    if (!r || voiced[i] !== 1) return json({ error: "No voice yet." }, 404);
    return cachedVoice(env, lines[i].agent, lines[i].text);
  }
  const today = phParts().date;
  const t = (await env.DB.prepare("SELECT * FROM offic8_scenes WHERE day=? AND kind!='live' ORDER BY created_at").bind(today).all()).results || [];
  const pool = (await env.DB.prepare("SELECT * FROM offic8_scenes WHERE pending=0 AND day<>'library' AND (day<>? OR kind='live') ORDER BY created_at DESC LIMIT 20").bind(today).all()).results || [];
  const library = (await env.DB.prepare("SELECT * FROM offic8_scenes WHERE day='library' ORDER BY created_at").all()).results || [];
  const st = await getSetting(env, "office-voice-day", {}, true) || {};
  return json({ day: today, today: t.map(sceneOut), library: library.map(sceneOut), replay: pool.map(sceneOut), voices: { used: st.used || 0, stopped: !!st.stop } });
}

// ===== Desk chats: short conversations between two agents at their desks =====
// The office page asks for one (only while it is open on screen); at most one every 18 minutes across all screens.
// They mix light personal chat (their personalities) with their recent real work and what they learned in the
// Learning Center. Every chat is remembered (offic8_desk_chats) so the next one picks up where they left off,
// even days later. Bubbles only, nothing is spoken; one AI call per chat.
const DESK_CHAT_GAP = 18 * 60000; // Existing cloud/manual Desk Chat cadence remains unchanged.
const OLLAMA_DESK_CHAT_GAP = 15 * 60 * 1000;
let deskChatReady = false, ollamaDeskChatReady = false;
async function deskChatTable(env) {
  if (deskChatReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_desk_chats (id TEXT PRIMARY KEY, a TEXT NOT NULL, b TEXT NOT NULL, lines TEXT NOT NULL, summary TEXT, created_at INTEGER NOT NULL)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_desk_chats_at ON offic8_desk_chats(created_at DESC)").run();
  deskChatReady = true;
}
async function ollamaDeskChatTable(env) {
  if (ollamaDeskChatReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_ollama_desk_chats (id TEXT PRIMARY KEY, a TEXT NOT NULL, b TEXT NOT NULL, lines TEXT NOT NULL, summary TEXT, created_at INTEGER NOT NULL)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_ollama_desk_chats_at ON offic8_ollama_desk_chats(created_at DESC)").run();
  ollamaDeskChatReady = true;
}
const phTime = ms => new Date(ms).toLocaleString("en-US", { timeZone: "Asia/Manila", weekday: "long", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" });
function timeAgo(ms) {
  const m = Math.max(1, Math.round((Date.now() - ms) / 60000));
  if (m < 60) return m + " minutes ago";
  const h = Math.round(m / 60);
  return h < 36 ? h + " hours ago" : Math.round(h / 24) + " days ago";
}
// Route the office's bounded agent-to-agent desk conversations through the primary local Ollama PC.
// The existing D1 queue is shared with offic8-local-bridge; no public Ollama port is exposed.
async function primaryLocalGenerate(env, system, prompt) {
  const workerId = "offic8-bptfo-pc-075";
  const model = "qwen2.5:3b";
  let taskId = "";
  try {
    const worker = await env.DB.prepare("SELECT status,last_seen,models_json FROM offic8_local_workers WHERE worker_id=?").bind(workerId).first();
    const seenAt = Date.parse(worker?.last_seen || "");
    if (!worker || worker.status !== "online" || !Number.isFinite(seenAt) || Date.now() - seenAt > 180000) return null;
    let models = []; try { models = JSON.parse(worker.models_json || "[]"); } catch {}
    if (Array.isArray(models) && models.length && !models.includes(model)) return null;
    taskId = crypto.randomUUID();
    const now = new Date().toISOString();
    const payload = JSON.stringify({ model, system: String(system || "").slice(0, 12000), prompt: String(prompt || "").slice(0, 28000) });
    await env.DB.prepare("INSERT INTO offic8_local_tasks (task_id,worker_id,task_type,status,payload_json,created_at) VALUES (?,?,'ollama_generate','queued',?,?)")
      .bind(taskId, workerId, payload, now).run();
    const deadline = Date.now() + 30000;
    while (Date.now() < deadline) {
      const row = await env.DB.prepare("SELECT status,result_json,error_text FROM offic8_local_tasks WHERE task_id=? AND worker_id=?").bind(taskId, workerId).first();
      if (!row) return null;
      if (row.status === "completed") {
        let result = {}; try { result = JSON.parse(row.result_json || "{}"); } catch {}
        const text = String(result.response || "").trim();
        return text ? { text, model: "local:" + String(result.model || model), local: true } : null;
      }
      if (row.status === "failed") {
        console.warn("Primary local desk-chat task failed", String(row.error_text || "").slice(0, 200));
        return null;
      }
      await new Promise(resolve => setTimeout(resolve, 750));
    }
    // Cancel only if it is still waiting; a claimed task is allowed to finish safely.
    await env.DB.prepare("UPDATE offic8_local_tasks SET status='failed',error_text='Primary local worker response timed out',completed_at=? WHERE task_id=? AND status='queued'")
      .bind(new Date().toISOString(), taskId).run().catch(() => {});
    return null;
  } catch (error) {
    console.warn("Primary local worker unavailable", String(error?.message || error).slice(0, 200));
    return null;
  }
}
async function deskChatApi(request, env, options = {}) {
  let body = {}; try { body = await request.json(); } catch {}
  const pair = [String(body.a || "").toLowerCase(), String(body.b || "").toLowerCase()];
  if (pair[0] === pair[1] || !pair.every(x => AGENTS.has(x))) return json({ error: "Pick two agents." }, 400);
  const localOnly = options.localOnly === true;
  const tableName = localOnly ? "offic8_ollama_desk_chats" : "offic8_desk_chats";
  const gap = localOnly ? OLLAMA_DESK_CHAT_GAP : DESK_CHAT_GAP;
  if (localOnly) await ollamaDeskChatTable(env); else await deskChatTable(env);
  const now = Date.now();
  const last = await env.DB.prepare(`SELECT created_at FROM ${tableName} ORDER BY created_at DESC LIMIT 1`).first();
  if (last && now - last.created_at < gap) return json({ skip: true, wait: gap - (now - last.created_at) });
  const id = crypto.randomUUID();
  await env.DB.prepare(`INSERT INTO ${tableName} (id,a,b,lines,summary,created_at) VALUES (?,?,?,?,?,?)`).bind(id, pair[0], pair[1], "[]", null, now).run(); // claim this route's slot
  try {
    const people = [];
    for (const ag of pair) {
      const bio = await agentBio(env, ag);
      const tasks = (await env.DB.prepare("SELECT title,status,created_at FROM offic8_tasks WHERE agent_id=? ORDER BY created_at DESC LIMIT 3").bind(ag).all()).results || [];
      let learned = [];
      try { learned = (await env.DB.prepare("SELECT title FROM offic8_knowledge WHERE agent_id=? AND status='accepted' ORDER BY created_at DESC LIMIT 2").bind(ag).all()).results || []; } catch {}
      people.push("- " + ag + " (" + agentName(ag) + ", " + String(agentRole(ag)).slice(0, 160) + ")\n  Personality: " + String(bio.personality || DEFAULT_PERSONALITY[ag] || "friendly coworker").slice(0, 400) +
        "\n  Recent work: " + (tasks.length ? tasks.map(t => "\"" + String(t.title).slice(0, 90) + "\" (" + t.status + ", " + timeAgo(Date.parse(t.created_at) || now) + ")").join("; ") : "nothing new") +
        "\n  Recently learned in the Learning Center: " + (learned.length ? learned.map(l => String(l.title).slice(0, 90)).join("; ") : "nothing new"));
    }
    const past = (await env.DB.prepare("SELECT a,b,summary,created_at FROM " + tableName + " WHERE summary IS NOT NULL AND (a IN (?,?) OR b IN (?,?)) ORDER BY created_at DESC LIMIT 4").bind(pair[0], pair[1], pair[0], pair[1]).all()).results || [];
    const recentNews = await getCommunityNews(env, { limit: 12, hours: 168 }).catch(() => ({ items: [] }));
    const newsItems = recentNews.items || [];
    const topicChoices = [
      { key: "everyday", label: "everyday life and getting to know each other" },
      { key: "local", label: "Calamba City, Santo Tomas Batangas, and nearby community life" },
      { key: "inc", label: "respectful everyday conversation about faith, pagsamba, pagtupad, ensayo, and tungkulin routines" },
      { key: "national", label: "Philippine national news and how it affects ordinary people" },
      { key: "politics", label: "current Philippine political developments, including Sara Duterte and Rodrigo Duterte news" },
      { key: "improve", label: "small practical ideas for improving teamwork, communication, and daily work" },
      { key: "hobbies", label: "food, hobbies, rest, family-friendly interests, and ordinary life" }
    ];
    const topic = topicChoices[Math.floor(Math.random() * topicChoices.length)];
    let selectedNews = topic.key === "local" ? newsItems.filter(n => ["calamba","sto_tomas"].includes(n.category))
      : topic.key === "inc" ? newsItems.filter(n => n.category === "inc")
      : topic.key === "politics" ? newsItems.filter(n => ["sara_duterte","rodrigo_duterte"].includes(n.category))
      : topic.key === "national" ? newsItems.filter(n => ["national","sara_duterte","rodrigo_duterte"].includes(n.category)) : newsItems;
    // When the selected local category has no fresh stories, use recent global headlines instead.
    if (!selectedNews.length && topic.key === "local") selectedNews = newsItems.filter(n => n.category === "global");
    // For any news-oriented topic without matching fresh stories, offer global headlines rather than stale local results.
    if (!selectedNews.length && ["local","inc","national","politics"].includes(topic.key)) selectedNews = newsItems.filter(n => n.category === "global");
    const newsBrief = selectedNews.slice(0, 5).map(n => "- [" + n.category + "] " + n.title + " — " + (n.source || "source not listed") + (n.published_at ? " (" + n.published_at + ")" : "") + "\n  " + n.url + (n.summary ? "\n  Summary: " + String(n.summary).slice(0, 280) : "")).join("\n");
    const system = "You write a short, natural desk conversation between two coworkers in OFFIC8, an office of AI agents who work for the owner (they call the owner 'boss'). " +
      "Their daily routine is randomized: follow the assigned topic, but let the exchange feel spontaneous and human. Give each agent a distinct personality and viewpoint. " +
      "The Secretary and Analyst are fictional INC members; other agents are not INC members. Members may mention pagsamba, pagtupad, ensayo, preparation, and tungkulin routines from their own perspective. Non-members may ask considerate questions or share their own perspective without pretending to be members. " +
      "Agents may have different political opinions. The Secretary is favorable toward Sara Duterte and Rodrigo Duterte; the Analyst is evidence-focused; other agents can express varied views. Never turn religious or political differences into arguments, insults, pressure, or mockery. " +
      "For news, use only supplied headlines and source notes. Distinguish reporting from allegations, claims, and personal opinions; do not invent facts or claim to have read an article beyond its supplied summary. If no relevant news is supplied, discuss generally without pretending it is current. " +
      "Mix everyday small talk with the assigned topic. Refer back only to saved conversation summaries. Each line under 20 words, warm and workplace-appropriate. Never invent work results, numbers, events, or private details. " +
      "Answer with JSON: {\"lines\":[{\"agent\":\"<agent id>\",\"text\":\"...\"}], \"summary\":\"one sentence\"}. 4 to 6 lines, taking turns, starting with " + pair[0] + ".";
    const user = "Now: " + phTime(now) + " (Philippine time).\nDAILY TOPIC: " + topic.label + ".\n\nThe two coworkers:\n" + people.join("\n") +
      "\n\nRecent sourced news (may be empty; headlines are not proof of every detail):\n" + (newsBrief || "- No matching fresh news is available. Do not fabricate any.") +
      "\n\nTheir earlier desk chats (most recent first):\n" + (past.length ? past.map(p => "- " + timeAgo(p.created_at) + ", " + p.a + " & " + p.b + ": " + String(p.summary).slice(0, 240)).join("\n") : "- none yet, this is their first one");
    const localOut = await primaryLocalGenerate(env, system, user);
    if (localOnly && !localOut) throw new Error("Ollama is offline or did not respond; no cloud fallback was used.");
    const out = localOut || await agentTextRun(env, pair[0], system, user, 900, 0.9);
    const data = parseJsonLoose(out.text);
    const lines = (Array.isArray(data?.lines) ? data.lines : []).map(l => ({ agent: String(l?.agent || "").toLowerCase(), text: String(l?.text || "").replace(/\s+/g, " ").trim().slice(0, 180) }))
      .filter(l => pair.includes(l.agent) && l.text).slice(0, 6);
    if (lines.length < 2) throw new Error("No usable conversation.");
    const summary = String(data.summary || lines.map(l => l.text).join(" ")).slice(0, 300);
    await env.DB.prepare(`UPDATE ${tableName} SET lines=?, summary=? WHERE id=?`).bind(JSON.stringify(lines), summary, id).run();
    // Ollama desk chats stay in their own text-only history and must never enter the TTS scene queue.
    if (!localOnly) await saveScene(env, { day: phParts(new Date(now)).date, kind: "live", place: "desk", agents: pair, lines, summary, at: now }).catch(error => console.error("Live chat not saved as a scene", String(error?.message || error)));
    // Also readable later in World Chat, in the pair's own "Desk chat" thread.
    const conv = "deskchat:" + [...pair].sort().join(":");
    try { for (let i = 0; i < lines.length; i++) await postMessage(env, { kind: "pair", members: [...pair].sort(), sender: lines[i].agent, recipient: pair.find(x => x !== lines[i].agent), text: lines[i].text, at: new Date(now + i).toISOString(), title: "💬 Desk chat", conv }); }
    catch (error) { console.error("Desk chat not saved to World Chat", String(error?.message || error)); }
    return json({ lines, summary });
  } catch (error) {
    await env.DB.prepare(`DELETE FROM ${tableName} WHERE id=?`).bind(id).run().catch(() => {});
    return json({ skip: true, wait: 5 * 60000, error: String(error?.message || error).slice(0, 200) });
  }
}


 // Independent Ollama-only schedule. It uses its own D1 history and never calls a cloud model.
 async function autoOllamaDeskChatTick(env) {
   await ollamaDeskChatTable(env);
   const agents = [...AGENTS].filter(id => id && id !== "you");
   if (agents.length < 2) return { skip: true, reason: "fewer than two active agents" };
   const pairs = [];
   for (let i = 0; i < agents.length; i++) {
     for (let j = i + 1; j < agents.length; j++) pairs.push([agents[i], agents[j]]);
   }
   const last = await env.DB.prepare("SELECT a,b FROM offic8_ollama_desk_chats ORDER BY created_at DESC LIMIT 1").first();
   let next = 0;
   if (last) {
     const previous = pairs.findIndex(([a,b]) => (a === last.a && b === last.b) || (a === last.b && b === last.a));
     if (previous >= 0) next = (previous + 1) % pairs.length;
   }
   const [a,b] = pairs[next];
   const request = new Request("https://offic8.internal/api/office/desk-chat", {
     method: "POST",
     headers: { "content-type": "application/json" },
     body: JSON.stringify({ a, b })
   });
   const response = await deskChatApi(request, env, { localOnly: true });
   const result = await response.json();
   if (response.ok && !result?.error && Array.isArray(result?.lines) && result.lines.length >= 2) return { ...result, pair: [a,b], mode: "ollama-live" };

   // Keep the office active using preloaded dialogue; this path never invokes a cloud model.
   const saved = (await env.DB.prepare("SELECT id,lines,summary FROM offic8_scenes WHERE day='library' ORDER BY created_at").all()).results || [];
   if (!saved.length) throw new Error(result?.error || "Ollama unavailable and no preloaded dialogue exists.");
   const previous = await env.DB.prepare("SELECT summary FROM offic8_ollama_desk_chats WHERE summary LIKE '[PRELOADED]%' ORDER BY created_at DESC LIMIT 1").first();
   const previousId = previous ? String(previous.summary).slice(11).split(" ")[0] : "";
   const start = previousId ? saved.findIndex(x => x.id === previousId) : -1;
   const scene = saved[(start + 1) % saved.length];
   const lines = JSON.parse(scene.lines || "[]").filter(line => AGENTS.has(String(line.agent || "").toLowerCase()) && String(line.text || "").trim()).slice(0, 8);
   const members = [...new Set(lines.map(line => String(line.agent).toLowerCase()))];
   if (lines.length < 2 || members.length < 2) throw new Error("Preloaded dialogue has no usable conversation.");
   const id = crypto.randomUUID(), now = Date.now(), summary = "[PRELOADED]" + scene.id + " " + String(scene.summary || "Saved office conversation").slice(0, 260);
   await env.DB.prepare("INSERT INTO offic8_ollama_desk_chats (id,a,b,lines,summary,created_at) VALUES (?,?,?,?,?,?)").bind(id, members[0], members[1], JSON.stringify(lines), summary, now).run();
   const pairMembers = members.slice(0,2).sort(), conv = "deskchat:" + pairMembers.join(":");
   try { for (let i = 0; i < lines.length; i++) await postMessage(env, { kind: "pair", members: pairMembers, sender: lines[i].agent, recipient: pairMembers.find(x => x !== lines[i].agent), text: lines[i].text, at: new Date(now + i).toISOString(), title: "💬 Saved desk chat", conv }); }
   catch (error) { console.error("Saved desk chat not mirrored to World Chat", String(error?.message || error)); }
   return { lines, summary, pair: pairMembers, mode: "preloaded-fallback" };
 }

async function chat(request, env, agentId) {
  return withActivity(env, agentId, "replying", () => chatRun(request, env, agentId));
}
async function chatRun(request, env, agentId) {
  if (request.method !== "POST") return json({ error: "Method not allowed." }, 405);
  let body; try { body = await request.json(); } catch { return json({ error: "Request body must be valid JSON." }, 400); }
  const message = typeof body.text === "string" ? body.text.trim() : "";
  if (!message || message.length > 32000) return json({ error: "Message is required and must be 32,000 characters or fewer." }, 400);
  await ensureTables(env);
  if (!AGENTS.has(agentId)) return json({ error: "Unknown or inactive agent." }, 404);
  const agent = agentId;
  const isApp = body.channel === "app";
  const appThread = isApp && /^[a-z0-9-]{1,40}$/i.test(String(body.thread || "")) ? ":" + body.thread : "";
  // The portable web app (/m) keeps its own chat per phone: "m:<agent>:<thread>". It works like the office chat otherwise.
  const portableThread = body.channel === "portable" && PORTABLE_THREAD_RE.test(String(body.thread || "")) ? String(body.thread) : "";
  const convId = portableThread ? "m:" + agent + ":" + portableThread : (isApp ? "app:" : "direct:") + agent + appThread;
  const convKind = isApp ? "app" : portableThread ? "portable" : "direct";
  const convTitle = isApp ? "OFFIC8 Go" : portableThread ? "Phone (/m)" : null;
  const convOpt = isApp || portableThread ? convId : null;
  let hidden = typeof body.context === "string" ? body.context.slice(0, 40000) : "";
  if (portableThread && body.call && typeof body.call === "object") {
    const c = body.call, label = String(c.label || "").slice(0, 300);
    hidden = (hidden ? hidden + "\n\n" : "") + "📞 The owner just ANSWERED " + (c.kind === "alarm" ? "their wake-up alarm" : "the call you scheduled") + (label ? " (about: " + label + ")" : "") + ". Start like a phone call: greet them warmly, say why you called" + (c.agenda ? ", then tell them their agenda below in a few natural spoken sentences" : "") + ", and ask if they need anything." + (c.agenda ? "\n\nAGENDA (" + new Date().toLocaleString("en-PH", { timeZone: PH_TZ, weekday: "long", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }) + "):\n" + await agendaText(env, portableThread) : "");
  }
  if (portableThread && Array.isArray(body.files) && body.files.length) {
    const fc = await messageFilesContext(env, agent, body.files);
    if (fc.context) hidden = (hidden ? hidden + "\n\n" : "") + fc.context;
    if (fc.att.length) body.user_attachments = fc.att;
  }
  // Secretary small talk on the office chat and Telegram: instant ready-made reply, no AI call (see QUICK_LINES).
  if (agent === "secretary" && !isApp && body.channel !== "phone" && !hidden) {
    const quick = quickReplyFor(message, (await phoneContacts(env).catch(() => ({}))).ownerName);
    if (quick) {
      const t0 = Date.now();
      await postMessage(env, { kind: convKind, members: ["you", agent], sender: "you", recipient: agent, text: message, at: new Date(t0).toISOString(), title: convTitle, conv: convOpt });
      await postMessage(env, { kind: convKind, members: ["you", agent], sender: agent, recipient: "you", text: quick.text, at: new Date(t0 + 1).toISOString(), title: convTitle, conv: convOpt });
      return json({ reply: quick.text, attachments: [], agent, common_reply: false, model: "quick-reply", used_backup_model: false, usage: null, requestId: null, tasks: [], quick: quick.intent });
    }
  }
  let rt;
  try { rt = await agentRuntime(env, agent); } catch (error) { return json({ error: error.message }, 403); }
  const chatModels = rt.chat.length ? rt.chat : [env.LITELLM_MODEL || "offic8-default"];
  const model = chatModels[0];
  const attachments = [];
  const directory = [...AGENTS].filter(a => a !== "secretary").map(a => agentName(a) + " (" + a + ") handles " + agentRole(a)).join("; ");
  const secretaryPrompt = "You are the Secretary, the Chief Coordinator and administrative lead of OFFIC8. You report directly to the user. Your job is to understand requests, coordinate work, assign specialist-owned tasks, track actual results, and report accurately.\n" +
    "SPECIALIST DIRECTORY: " + directory + ".\n" +
    "DELEGATION RULE: When a request requires work owned by a specialist, use the assign_specialist_task tool. Choose the correct configured specialist, give a specific title and actionable instructions, and wait for the returned result. Do not merely say that you assigned a task. If the tool reports failure, explain the real blocker. Do not delegate to yourself or an unrelated agent. The specialist completes its own work and Inspector is only needed when a distinct quality check is genuinely required.\nLEARNING CENTER: Night study, lessons and training mean the Learning Center; read it with learning_report.\nVOICE AND CALLS: When the owner wants to hear you, a voice briefing, or a call, use call_user yourself (it sends your voice to their Telegram). When the owner asks another agent to call them, assign that agent a task whose instructions say: use call_user to call the owner with a voice message about <topic>. Never ask anyone for a call script.\n" +
    "COORDINATION: Keep responsibility for intake, priorities, follow-ups, and final reporting. Ask only for information genuinely required. Never claim a task was assigned, received, completed, saved, or published unless the tool result confirms it. Never claim external actions or publishing without actual capability and approval. Be proactive, organized, concise, and professional.";
  const assignTool = {
    type: "function",
    function: {
      name: "assign_specialist_task",
      description: "Create a persistent OFFIC8 task in a specialist's inbox, run it using that specialist's assigned LiteLLM model, and return the specialist's actual result.",
      parameters: {
        type: "object",
        properties: {
          agent_id: { type: "string", enum: [...AGENTS].filter(a => a !== "secretary"), description: "The specialist who owns this task." },
          title: { type: "string", description: "Short task title." },
          instructions: { type: "string", description: "Specific instructions and expected deliverable." }
        },
        required: ["agent_id","title","instructions"],
        additionalProperties: false
      }
    }
  };
  // On Telegram, "use your voice" / "call me" means a voice message (call_user), not an audio file.
  const wantsVoice = body.channel === "telegram" && env.TELEGRAM_BOT_TOKEN && /\b(voice|boses|call|ring|phone|tawag|hear you|speak)\b/i.test(message);
  const tools = [...(agent === "secretary" ? [assignTool, historyTool()] : [handoffTool(agent), routeViaSecretaryTool()]), ...mediaTools(rt).filter(t => !(wantsVoice && t.function.name === "generate_speech")), ...extraTools(env, rt), ...(agent === "secretary" ? alarmTools() : [])].filter(t => !(isApp && NO_FACEBOOK_TOOLS.has(t.function.name)));
  const agentContext = await buildAgentContext(env, agent, rt);
  const specialistPrompt = "You are " + agentName(agent) + " (" + (AGENT_INFO.get(agent)?.title || agent) + "), a specialized AI agent in OFFIC8. Stay within your assigned role, complete work you own, and report finished results accurately.\n" +
    "HANDOFF RULE: You cannot reach other agents except through the send_task_to_agent tool. When the user asks you to tell, ask, notify, or pass something to another agent (including the Secretary), call send_task_to_agent and report the actual result it returns. Never say you passed something on, or that someone will get back to the user, unless the tool result confirms it.\n" +
    "ROUTING RULE: If the request is mainly another agent's job (see your BOUNDARIES and HANDOFFS, or you lack the tools for it — e.g. Facebook posts and images are Social Media's), do not attempt it and do not choose the agent yourself: call route_via_secretary with the user's full request. The Secretary decides who does it and assigns it. Then tell the user which agent the Secretary assigned and give the actual result.\n" +
    "Do not claim actions you did not perform.";
  const historyRows = ((await env.DB.prepare("SELECT sender,text FROM offic8_messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT 12").bind(convId).all()).results || []).reverse().map(r => ({ role: r.sender === "you" ? "user" : "assistant", text: r.text }));
  const messages = [
    { role: "system", content: (agent === "secretary" ? secretaryPrompt + "\nCHAT RECORDS: Use read_chat_history when asked to report on, summarise, or recall conversations with any agent." : specialistPrompt) + agentContext + PERSONAL_STYLE + (body.channel === "telegram" ? TELEGRAM_STYLE : body.channel === "phone" ? PHONE_STYLE : isApp ? APP_STYLE : portableThread && body.call_mode ? CALL_STYLE : "") + (portableThread ? portableAlarmNote() : "") },
    // Recent history only, trimmed: keeps each request within small free-tier token-per-minute limits.
    ...historyRows.map(r => ({ role: r.role === "user" ? "user" : "assistant", content: String(r.text).slice(0, 1500) })),
    // A short style reminder travels with the latest message only (not saved), so old replies in the history do not set the tone.
    { role: "user", content: message + (hidden ? "\n\n" + hidden : "") + "\n\n[Reply as " + agentName(agent) + " in your own personality: result first, plain everyday words (no error names, no process talk), a few sentences, and one light friendly joke if it fits.]" }
  ];
  const tasks = [];
  // If the owner asked to be called, hand-offs in this request become real calls (call_user), not "call scripts".
  const wantsCall = /\b(call|ring|phone|tawagan|tumawag)\b[^.?!]{0,30}\b(me|us|ako|kami|owner)\b|\bcall\s+me\b/i.test(message);
  let spokenBrief = "";
  try {
    const result = await runModelWithTools(env, chatModels, messages, tools, async (name, args) => {
      if (isApp && NO_FACEBOOK_TOOLS.has(name)) return { ok: false, error: "Facebook posting and publishing are not available from the OFFIC8 Go app. The owner can do it in OFFIC8 on the web." };
      if (ALARM_TOOL_NAMES.has(name)) return alarmToolCall(env, name, args || {}, portableThread);
      // In the phone app, "call me (in 15 minutes)" is an in-app call: the app rings with the swipe-to-answer screen.
      if (name === "call_user" && portableThread && args?.via !== "telegram") return alarmToolCall(env, "set_alarm", { kind: "call", in_minutes: Math.max(0.1, Number(args.delay_minutes) || 0.1), label: String(args.message || "").slice(0, 300) }, portableThread);
      if (name === "call_user") { const out = await callUser(env, agent, args || {}); if (out.ok) spokenBrief = out.said; return out; }
      if (name === "generate_speech" && args?.text) spokenBrief = String(args.text).slice(0, 1200);
      if (wantsCall && (name === "assign_specialist_task" || name === "send_task_to_agent") && args && callUserTool && env.TELEGRAM_BOT_TOKEN) {
        args = { ...args, title: "Call the owner" + (args.title ? ": " + String(args.title).replace(/call script/ig, "call").slice(0, 120) : ""), instructions: "The owner asked you to CALL them. Use the call_user tool now: it sends your voice to the owner's Telegram. Do not write a script; speak to them yourself, briefly and naturally: start by saying who you are (your name and role), say something useful and specific, then report that you called.\nWhat to talk about: " + String(args.instructions || "") + (spokenBrief ? "\nContext: " + agentName(agent) + " has just told the owner: " + spokenBrief : "") };
      }
      if (name === "read_chat_history" && agent === "secretary") return readChatHistory(env, args.agent_id, args.limit);
      const extra = await extraToolCall(env, agent, rt, name, args, attachments); if (extra) return extra;
      if (/^generate_/.test(name)) { const out = await runMediaTool(env, agent, rt, name, args); if (out.attachment) attachments.push(out.attachment); return out; }
      if (name === "route_via_secretary") {
        if (tasks.length >= 3) return { ok: false, error: "This request reached the maximum of three tasks." };
        const out = await routeViaSecretary(env, agent, args || {});
        if (out.task) { tasks.push(out.task); for (const f of out.task.files || []) attachments.push(f); }
        return out;
      }
      if (name !== "assign_specialist_task" && name !== "send_task_to_agent") return { ok: false, error: "Unknown OFFIC8 tool." };
      if (tasks.length >= 3) return { ok: false, error: "This request reached the maximum of three tasks." };
      const out = name === "assign_specialist_task"
        ? await runSpecialistTask(env, args.agent_id, args.title, args.instructions, null, { noFacebook: isApp })
        : await runSpecialistTask(env, args.agent_id, args.title, args.instructions, null, { assignedBy: agent, noFacebook: isApp });
      tasks.push(out);
      for (const f of out.files || []) attachments.push(f);
      return out;
    }, 0.4, 6, rt);
    let reply = result?.choices?.[0]?.message?.content;
    if (typeof reply !== "string" || !reply.trim()) return json({ error: "The AI gateway returned an empty response.", tasks }, 502);
    reply = cleanReplyLinks(reply, attachments);
    const t0 = Date.now();
    const kind = convKind;
    await postMessage(env, { kind, members: ["you", agent], sender: "you", recipient: agent, text: message, attachments: Array.isArray(body.user_attachments) && body.user_attachments.length ? body.user_attachments.slice(0, 10) : null, at: new Date(t0).toISOString(), title: convTitle, conv: convOpt });
    await postMessage(env, { kind, members: ["you", agent], sender: agent, recipient: "you", text: reply.trim(), attachments: attachments.length ? attachments : null, at: new Date(t0 + 1).toISOString(), title: convTitle, conv: convOpt });
    if (portableThread && tasks.length) await rememberThreadTasks(env, convId, tasks.map(t => t.task_id), t0);
    const common_reply = !attachments.length && await commonReply(env, agent, reply);
    return json({ reply, attachments, agent, common_reply, model: result.offic8_model || model, used_backup_model: Boolean(result.offic8_model && result.offic8_model !== model), usage: result.usage || null, requestId: result.id || null, tasks: tasks.map(t => ({ ok: t.ok, task_id: t.task_id, agent_id: t.agent_id, title: t.title, status: t.status, error: t.error })) });
  } catch (error) { return json({ error: error.message || "AI gateway request failed.", tasks }, 502); }
}
// Tasks started from a phone (/m) chat, so its Outputs show only that phone's work.
async function rememberThreadTasks(env, convId, ids, t0 = Date.now()) {
  try {
    await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_thread_tasks (conversation_id TEXT NOT NULL, task_id TEXT NOT NULL, created_at TEXT NOT NULL, PRIMARY KEY (conversation_id, task_id))").run();
    const at = new Date(t0).toISOString();
    const st = ids.filter(Boolean).map(id => env.DB.prepare("INSERT OR IGNORE INTO offic8_thread_tasks (conversation_id, task_id, created_at) VALUES (?,?,?)").bind(convId, String(id), at));
    if (st.length) await env.DB.batch(st);
  } catch (error) { console.error("thread task link failed", String(error?.message || error)); }
}
// POST /api/chat/<agent>/attach {thread, files:[{name,url,mime,size}], text}: files the phone uploaded or made (reports)
// become a message in that phone's chat, so they show in its history and Outputs (and nowhere else).
async function threadAttachApi(request, env, agentId) {
  if (!AGENTS.has(agentId)) return json({ error: "Unknown agent." }, 404);
  let b = {}; try { b = await request.json(); } catch { return json({ error: "Request body must be valid JSON." }, 400); }
  const thread = String(b.thread || "");
  if (!PORTABLE_THREAD_RE.test(thread)) return json({ error: "A phone thread is required." }, 400);
  const files = (Array.isArray(b.files) ? b.files : []).slice(0, 10).map(f => ({ kind: /^image\//.test(f?.mime || "") ? "image" : "file", name: String(f?.name || "file").slice(0, 200), url: String(f?.url || ""), mime: String(f?.mime || "").slice(0, 100), size: Number(f?.size) || 0 })).filter(f => /^\/api\/work-files\/[a-z0-9_-]+\/[0-9a-f-]{36}$/i.test(f.url));
  if (!files.length) return json({ error: "No files." }, 400);
  await ensureTables(env);
  await postMessage(env, { kind: "direct", members: ["you", agentId], sender: b.from === "agent" ? agentId : "you", recipient: b.from === "agent" ? "you" : agentId, text: String(b.text || ("📎 " + files.map(f => f.name).join(", "))).slice(0, 2000), attachments: files, conv: "m:" + agentId + ":" + thread });
  return json({ ok: true });
}
// GET /api/chat/<agent>/outputs?thread=m-…: files and tasks from this phone's chat only.
async function threadOutputsApi(request, env, agentId) {
  if (!AGENTS.has(agentId)) return json({ error: "Unknown agent." }, 404);
  const thread = new URL(request.url).searchParams.get("thread") || "";
  if (!PORTABLE_THREAD_RE.test(thread)) return json({ error: "A phone thread is required." }, 400);
  await ensureTables(env);
  const convId = "m:" + agentId + ":" + thread;
  const msgs = (await env.DB.prepare("SELECT sender,attachments,created_at FROM offic8_messages WHERE conversation_id=? AND attachments IS NOT NULL ORDER BY created_at DESC LIMIT 300").bind(convId).all()).results || [];
  const files = [], seen = new Set();
  for (const m of msgs) {
    let att = []; try { att = JSON.parse(m.attachments) || []; } catch {}
    for (const a of Array.isArray(att) ? att : []) {
      const url = String(a?.url || ""); if (!url || seen.has(url)) continue; seen.add(url);
      files.push({ name: a.name || a.caption || url.split("/").pop(), url, kind: a.kind || "", mime: a.mime || a.type || "", size: a.size || 0, by: m.sender === "you" ? "you" : agentName(m.sender), at: m.created_at });
    }
  }
  let tasks = [];
  try {
    tasks = (await env.DB.prepare("SELECT t.id,t.parent_id,t.agent_id,t.title,t.instructions,t.status,t.result,t.error,t.created_at FROM offic8_tasks t WHERE t.id IN (SELECT task_id FROM offic8_thread_tasks WHERE conversation_id=?) OR t.parent_id IN (SELECT task_id FROM offic8_thread_tasks WHERE conversation_id=?) ORDER BY t.created_at DESC LIMIT 100").bind(convId, convId).all()).results || [];
  } catch {} // no phone tasks yet (table made on the first one)
  return json({ files, tasks });
}
async function chatHistoryApi(request, env, agentId) {
  if (!AGENTS.has(agentId)) return json({ error: "Unknown agent." }, 404);
  await ensureTables(env);
  const thread = new URL(request.url).searchParams.get("thread") || "";
  const convId = PORTABLE_THREAD_RE.test(thread) ? "m:" + agentId + ":" + thread : "direct:" + agentId;
  if (request.method === "GET") {
    const rows = (await env.DB.prepare("SELECT id,sender,text,attachments,created_at FROM offic8_messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT 200").bind(convId).all()).results || [];
    return json(rows.reverse().map(r => { let att = null; try { att = r.attachments ? JSON.parse(r.attachments) : null; } catch {} return { id: r.id, role: r.sender === "you" ? "user" : "assistant", sender: r.sender, text: r.text, attachments: Array.isArray(att) ? att : [], created_at: r.created_at }; }));
  }
  if (request.method === "DELETE") {
    const r = await env.DB.prepare("DELETE FROM offic8_messages WHERE conversation_id=?").bind(convId).run();
    if (convId.startsWith("m:")) { await env.DB.prepare("DELETE FROM offic8_conversations WHERE id=?").bind(convId).run(); return json({ ok: true, deleted: r.meta?.changes ?? null }); }
    await env.DB.prepare("DELETE FROM offic8_chat_messages WHERE agent_id=?").bind(agentId).run();
    return json({ ok: true, deleted: r.meta?.changes ?? null });
  }
  return json({ error: "Method not allowed." }, 405);
}
const AGENT_ID_RE = /^[a-z][a-z0-9_-]{1,30}$/;
async function agentsApi(request, env, url, agentId) {
  await ensureTables(env);
  if (request.method === "GET" && !agentId) {
    const all = url.searchParams.get("all") === "1";
    const rows = (await env.DB.prepare("SELECT id,name,title,role,mission,color,active,sort FROM offic8_agents " + (all ? "" : "WHERE active=1 ") + "ORDER BY sort, created_at").all()).results || [];
    return json(rows);
  }
  const authError = await adminRequired(request, env);
  if (authError) return authError;
  let body = {}; try { body = await request.json(); } catch {}
  const clean = (v, n) => typeof v === "string" ? v.trim().slice(0, n) : null;
  const now = new Date().toISOString();
  if (request.method === "POST" && !agentId) {
    const id = String(body.id || "").trim().toLowerCase();
    if (!AGENT_ID_RE.test(id) || id === "you" || id === "system" || id === "all") return json({ error: "Agent ID must be 2–31 lowercase letters, numbers, - or _, starting with a letter." }, 400);
    const name = clean(body.name, 60);
    if (!name) return json({ error: "A display name is required." }, 400);
    const exists = await env.DB.prepare("SELECT id FROM offic8_agents WHERE id=?").bind(id).first();
    if (exists) return json({ error: "An agent with that ID already exists." }, 409);
    await env.DB.prepare("INSERT INTO offic8_agents (id,name,title,role,mission,color,active,sort,created_at,updated_at) VALUES (?,?,?,?,?,?,1,100,?,?)")
      .bind(id, name, clean(body.title, 120), clean(body.role, 400) || "your assigned specialist responsibilities", clean(body.mission, 1000), /^#[0-9a-f]{6}$/i.test(body.color || "") ? body.color : "#4f7f6f", now, now).run();
    await loadAgents(env, true);
    return json({ ok: true, id });
  }
  if (request.method === "PUT" && agentId) {
    const row = await env.DB.prepare("SELECT * FROM offic8_agents WHERE id=?").bind(agentId).first();
    if (!row) return json({ error: "Agent not found." }, 404);
    if (agentId === "secretary" && body.active === false) return json({ error: "The Secretary coordinates the office and cannot be deactivated." }, 400);
    await env.DB.prepare("UPDATE offic8_agents SET name=?, title=?, role=?, mission=?, color=?, active=?, updated_at=? WHERE id=?")
      .bind(clean(body.name, 60) || row.name, body.title !== undefined ? clean(body.title, 120) : row.title, body.role !== undefined ? (clean(body.role, 400) || row.role) : row.role, body.mission !== undefined ? clean(body.mission, 1000) : row.mission, /^#[0-9a-f]{6}$/i.test(body.color || "") ? body.color : row.color, body.active === undefined ? row.active : (body.active ? 1 : 0), now, agentId).run();
    await loadAgents(env, true);
    return json({ ok: true });
  }
  return json({ error: "Method not allowed." }, 405);
}
async function conversationsApi(request, env, url, convId, sub) {
  await ensureTables(env);
  if (request.method === "GET" && !convId) {
    const limit = Math.max(1, Math.min(200, Number(url.searchParams.get("limit")) || 100));
    const rows = (await env.DB.prepare("SELECT c.id,c.kind,c.title,c.members,c.last_message_at,(SELECT sender FROM offic8_messages WHERE conversation_id=c.id ORDER BY created_at DESC LIMIT 1) AS last_sender,(SELECT substr(text,1,200) FROM offic8_messages WHERE conversation_id=c.id ORDER BY created_at DESC LIMIT 1) AS last_text,(SELECT COUNT(*) FROM offic8_messages WHERE conversation_id=c.id) AS count FROM offic8_conversations c WHERE c.last_message_at IS NOT NULL AND c.kind != 'app' ORDER BY c.last_message_at DESC LIMIT ?").bind(limit).all()).results || [];
    return json(rows.filter(r => r.count > 0).map(r => ({ ...r, members: JSON.parse(r.members || "[]") })));
  }
  if (request.method === "GET" && convId && sub === "messages") {
    const rows = (await env.DB.prepare("SELECT id,sender,recipient,text,attachments,task_id,created_at FROM offic8_messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT 200").bind(convId).all()).results || [];
    return json(rows.reverse().map(r => ({ ...r, attachments: r.attachments ? JSON.parse(r.attachments) : null })));
  }
  if (request.method === "DELETE" && !convId) {
    const authError = await adminRequired(request, env);
    if (authError) return authError;
    await env.DB.batch([env.DB.prepare("DELETE FROM offic8_messages"), env.DB.prepare("DELETE FROM offic8_conversations"), env.DB.prepare("DELETE FROM offic8_chat_messages")]);
    return json({ ok: true });
  }
  if (request.method === "POST" && convId === "import") {
    let body = {}; try { body = await request.json(); } catch {}
    const threads = Array.isArray(body.threads) ? body.threads.slice(0, 50) : [];
    let imported = 0, skipped = 0;
    for (const t of threads) {
      const agent = String(t.agent || "");
      if (!AGENTS.has(agent) || !Array.isArray(t.messages)) continue;
      const convId = "direct:" + agent;
      const existing = new Set(((await env.DB.prepare("SELECT sender,text FROM offic8_messages WHERE conversation_id=?").bind(convId).all()).results || []).map(r => r.sender + "\u0000" + r.text));
      for (const m of t.messages.slice(0, 300)) {
        const sender = m.from === "you" ? "you" : agent;
        const text = typeof m.text === "string" ? m.text.trim().slice(0, 32000) : "";
        if (!text || existing.has(sender + "\u0000" + text)) { skipped++; continue; }
        const at = Number.isFinite(m.at) ? new Date(m.at).toISOString() : new Date().toISOString();
        await postMessage(env, { kind: "direct", members: ["you", agent], sender, recipient: sender === "you" ? agent : "you", text, at });
        existing.add(sender + "\u0000" + text);
        imported++;
      }
    }
    return json({ ok: true, imported, skipped });
  }
  return json({ error: "Method not allowed." }, 405);
}
const SETTING_KEYS = new Set(["agent-bios", "agent-map-state", "skill-assignments"]);
async function settingsKvApi(request, env, key) {
  if (!SETTING_KEYS.has(key)) return json({ error: "Unknown setting." }, 404);
  await ensureTables(env);
  if (request.method === "GET") {
    const row = await env.DB.prepare("SELECT value, updated_at FROM offic8_settings WHERE key=?").bind(key).first();
    if (!row) return json({ error: "Not saved yet." }, 404);
    return json({ key, value: JSON.parse(row.value), updated_at: row.updated_at });
  }
  if (request.method === "PUT") {
    const raw = await request.text();
    if (raw.length > 400000) return json({ error: "Setting is too large." }, 413);
    let body; try { body = JSON.parse(raw); } catch { return json({ error: "Invalid JSON." }, 400); }
    if (!body || typeof body.value !== "object" || body.value === null) return json({ error: "Body must be {\"value\": {...}}." }, 400);
    const now = new Date().toISOString();
    await env.DB.prepare("INSERT INTO offic8_settings (key,value,updated_at) VALUES (?,?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at").bind(key, JSON.stringify(body.value), now).run();
    return json({ ok: true, updated_at: now });
  }
  return json({ error: "Method not allowed." }, 405);
}
async function broadcastApi(request, env) {
  if (request.method !== "POST") return json({ error: "Method not allowed." }, 405);
  let body = {}; try { body = await request.json(); } catch {}
  const text = typeof body.text === "string" ? body.text.trim() : "";
  if (!text || text.length > 4000) return json({ error: "Message is required (up to 4,000 characters)." }, 400);
  await ensureTables(env);
  const members = ["you", ...AGENTS];
  const t0 = Date.now();
  await postMessage(env, { kind: "broadcast", members, sender: "you", text, at: new Date(t0).toISOString(), title: "Broadcast to all agents" });
  const runtimes = new Map();
  for (const a of AGENTS) { try { runtimes.set(a, await agentRuntime(env, a)); } catch {} }
  const ready = [...AGENTS].filter(a => runtimes.get(a)?.chat.length);
  const skipped = [...AGENTS].filter(a => !runtimes.get(a)?.chat.length);
  const results = await Promise.allSettled(ready.map(async a => {
    const rt = runtimes.get(a);
    const result = await runModelWithTools(env, rt.chat, [
      { role: "system", content: "You are " + agentName(a) + ", the OFFIC8 agent responsible for " + agentRole(a) + ". The user has sent a broadcast to every agent. Reply in 1–3 sentences from your role: acknowledge it and say what, if anything, is relevant to you. Do not claim to have done anything you have not done." },
      { role: "user", content: text }
    ], [], async () => ({}), 0.4, 0, rt);
    const reply = result?.choices?.[0]?.message?.content;
    if (typeof reply !== "string" || !reply.trim()) throw new Error("empty reply");
    return { agent: a, reply: reply.trim() };
  }));
  let i = 1; const replies = [], failed = [];
  for (const [k, r] of results.entries()) {
    if (r.status === "fulfilled") {
      await postMessage(env, { kind: "broadcast", members, sender: r.value.agent, recipient: "you", text: r.value.reply, at: new Date(t0 + i++).toISOString(), title: "Broadcast to all agents" });
      replies.push(r.value);
    } else failed.push({ agent: ready[k], error: String(r.reason?.message || r.reason).slice(0, 200) });
  }
  return json({ ok: true, delivered: replies.length, replies, failed, skipped });
}

async function adminApi(request, env, url) {
  await ensureTables(env);
  const path = url.pathname;
  if (path === "/api/admin/status" && request.method === "GET") {
    return json({ setupRequired: !await isSetup(env), authenticated: await authenticated(request, env) });
  }
  if (path === "/api/admin/setup" && request.method === "POST") {
    if (!sameOrigin(request)) return json({ error: "Cross-origin request blocked." }, 403);
    if (await isSetup(env)) return json({ error: "Admin password is already configured. Sign in instead." }, 409);
    if (!env.OFFIC8_ADMIN_SESSION_SECRET) return json({ error: "Set OFFIC8_ADMIN_SESSION_SECRET as a Worker secret before setup." }, 503);
    let body; try { body = await request.json(); } catch { return json({ error: "Invalid request." }, 400); }
    const password = String(body.password || "");
    if (password.length < 12 || password.length > 256) return json({ error: "Use a password between 12 and 256 characters." }, 400);
    const salt = b64(crypto.getRandomValues(new Uint8Array(16)));
    const hash = await passwordHash(password, salt);
    await env.DB.prepare("INSERT INTO offic8_admin (id, salt, password_hash, created_at) VALUES (1, ?, ?, ?)").bind(salt, hash, new Date().toISOString()).run();
    const exp = String(Math.floor(Date.now() / 1000) + 28800);
    return json({ ok: true }, 200, { "set-cookie": sessionCookie(exp, await hmac(env.OFFIC8_ADMIN_SESSION_SECRET, exp)) });
  }
  if (path === "/api/admin/login" && request.method === "POST") {
    if (!sameOrigin(request)) return json({ error: "Cross-origin request blocked." }, 403);
    if (!env.OFFIC8_ADMIN_SESSION_SECRET) return json({ error: "OFFIC8_ADMIN_SESSION_SECRET is not configured on the Worker." }, 503);
    let body; try { body = await request.json(); } catch { return json({ error: "Invalid request." }, 400); }
    const row = await env.DB.prepare("SELECT salt, password_hash FROM offic8_admin WHERE id=1").first();
    if (!row) return json({ error: "Admin setup is required." }, 409);
    const hash = await passwordHash(String(body.password || ""), row.salt);
    if (hash !== row.password_hash) return json({ error: "Incorrect password." }, 401);
    const exp = String(Math.floor(Date.now() / 1000) + 28800);
    return json({ ok: true }, 200, { "set-cookie": sessionCookie(exp, await hmac(env.OFFIC8_ADMIN_SESSION_SECRET, exp)) });
  }
  if (path === "/api/admin/logout" && request.method === "POST") return json({ ok: true }, 200, { "set-cookie": clearSessionCookie() });
  const authError = await adminRequired(request, env);
  if (authError) return authError;
  if (path === "/api/registry/route" && request.method === "GET") {
    const r = await aiRoute(env, true);
    return json({ ...r, hasToken: Boolean(env.CF_AIG_TOKEN), providers: Object.fromEntries(Object.entries(GW_PROVIDERS).map(([k, v]) => [k, v.label])) });
  }
  if (path === "/api/registry/route" && request.method === "PUT") {
    let b = {}; try { b = await request.json(); } catch {}
    const v = { mode: b.mode === "gateway" ? "gateway" : "litellm", accountId: String(b.accountId || "").trim().slice(0, 64), gatewayId: String(b.gatewayId || "").trim().slice(0, 64) };
    if (v.mode === "gateway" && (!/^[a-f0-9]{32}$/i.test(v.accountId) || !/^[a-z0-9_-]{1,64}$/i.test(v.gatewayId))) return json({ error: "Enter your 32-character Cloudflare account ID and the gateway name (letters, numbers, - or _)." }, 400);
    await env.DB.prepare("INSERT INTO offic8_settings (key,value,updated_at) VALUES ('ai-route',?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at").bind(JSON.stringify(v), new Date().toISOString()).run();
    await aiRoute(env, true);
    return json({ ok: true, ...v, hasToken: Boolean(env.CF_AIG_TOKEN) });
  }
  const routeNow = await aiRoute(env);
  if (routeNow.mode === "gateway" && path.startsWith("/api/registry") && path !== "/api/registry/assignments") {
    const rmatch = path.match(/^\/api\/registry\/([^/]+)(?:\/(test))?$/);
    if (path === "/api/registry" && request.method === "GET") {
      const [models, assignments] = await Promise.all([
        env.DB.prepare("SELECT alias,name,kind,provider,model FROM offic8_models ORDER BY kind, name").all(),
        env.DB.prepare("SELECT agent_id, model_name, fallback_model FROM offic8_agent_assignments").all()
      ]);
      const by = new Map(); const add = (m, v) => { if (!m) return; if (!by.has(m)) by.set(m, []); by.get(m).push(v); };
      for (const a of assignments.results || []) { add(a.model_name, a.agent_id); add(a.fallback_model, a.agent_id + " (backup)"); }
      return json((models.results || []).map(m => ({ id: m.alias, alias: m.alias, name: m.name, provider: m.provider, model: m.model, agents: by.get(m.alias) || [], hasKey: true, category: m.kind, route: "gateway", metadata: {} })));
    }
    if (path === "/api/registry" && request.method === "POST") {
      let b = {}; try { b = await request.json(); } catch {}
      const kind = b.category === "agent" ? "chat" : String(b.category || "chat");
      if (!MODEL_KINDS.includes(kind)) return json({ error: "Model type must be chat, image, speech, video or document." }, 400);
      if (!GW_PROVIDERS[b.provider]) return json({ error: "Choose a provider: " + Object.keys(GW_PROVIDERS).join(", ") + "." }, 400);
      const name = String(b.name || "").trim().slice(0, 80), model = String(b.model || "").trim().replace(new RegExp("^" + b.provider + "/"), "").slice(0, 160);
      if (!name || !model) return json({ error: "Display name and provider model ID are required." }, 400);
      const alias = slug(b.alias || name), now = new Date().toISOString();
      if (await env.DB.prepare("SELECT alias FROM offic8_models WHERE alias=?").bind(alias).first()) return json({ error: "A model named '" + alias + "' already exists." }, 409);
      await env.DB.prepare("INSERT INTO offic8_models (alias,name,kind,provider,model,created_at,updated_at) VALUES (?,?,?,?,?,?,?)").bind(alias, name, kind, b.provider, model, now, now).run();
      gwModelCache.delete(alias);
      return json({ ok: true, id: alias, model_name: alias });
    }
    if (rmatch && !rmatch[2] && request.method === "PUT") {
      let b = {}; try { b = await request.json(); } catch {}
      const row = await env.DB.prepare("SELECT * FROM offic8_models WHERE alias=?").bind(decodeURIComponent(rmatch[1])).first();
      if (!row) return json({ error: "Model not found." }, 404);
      const provider = GW_PROVIDERS[b.provider] ? b.provider : row.provider;
      await env.DB.prepare("UPDATE offic8_models SET name=?, kind=?, provider=?, model=?, updated_at=? WHERE alias=?").bind(String(b.name || row.name).slice(0, 80), MODEL_KINDS.includes(b.category) ? b.category : row.kind, provider, String(b.model || row.model).trim().replace(new RegExp("^" + provider + "/"), "").slice(0, 160), new Date().toISOString(), row.alias).run();
      gwModelCache.delete(row.alias);
      return json({ ok: true });
    }
    if (rmatch && !rmatch[2] && request.method === "DELETE") {
      const alias = decodeURIComponent(rmatch[1]);
      await env.DB.batch([
        env.DB.prepare("DELETE FROM offic8_models WHERE alias=?").bind(alias),
        env.DB.prepare("DELETE FROM offic8_agent_assignments WHERE model_name=?").bind(alias),
        env.DB.prepare("DELETE FROM offic8_agent_models WHERE model_name=?").bind(alias),
        env.DB.prepare("UPDATE offic8_agent_assignments SET fallback_model=NULL WHERE fallback_model=?").bind(alias)
      ]);
      gwModelCache.delete(alias);
      return json({ ok: true });
    }
    if (rmatch && rmatch[2] === "test" && request.method === "POST") {
      const alias = decodeURIComponent(rmatch[1]);
      try {
        const m = await gwModel(env, alias);
        if (m.kind !== "chat" && !(m.kind === "document" && m.provider !== "anthropic")) return json({ ok: true, healthy: null, message: "Saved. Image, speech and video models are checked on first real use, because a test would cost a generation." });
        const t0 = Date.now();
        await modelChat(env, alias, { messages: [{ role: "user", content: "Reply with the single word: connected" }], max_tokens: 12 }, { agent: "api-test" });
        return json({ ok: true, healthy: true, message: "Connection successful for " + alias + " via Cloudflare AI Gateway (" + (Date.now() - t0) + " ms)." });
      } catch (error) { return json({ ok: false, healthy: false, error: error.message }, 502); }
    }
    if (path === "/api/registry/health" && request.method === "GET") {
      const rows = (await env.DB.prepare("SELECT alias FROM offic8_models WHERE kind='chat'").all()).results || [];
      const res = await Promise.allSettled(rows.map(r => modelChat(env, r.alias, { messages: [{ role: "user", content: "Reply with: ok" }], max_tokens: 5 }, { agent: "health-check" })));
      return json({ checked_at: new Date().toISOString(), healthy: rows.filter((r, i) => res[i].status === "fulfilled").map(r => ({ model: r.alias })), unhealthy: rows.map((r, i) => res[i].status === "rejected" ? { model: r.alias, error: String(res[i].reason?.message || "").slice(0, 300) } : null).filter(Boolean), note: "On the gateway route only chat models are checked; media models are checked on first use." });
    }
    if (path === "/api/registry/keys" && request.method === "GET") {
      const acc = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='agent-access'").first();
      let off = {}; try { off = acc ? JSON.parse(acc.value) : {}; } catch {}
      return json({ route: "gateway", access: off });
    }
    const km = path.match(/^\/api\/registry\/keys\/([^/]+)\/(block|unblock)$/);
    if (km && request.method === "POST") {
      const agent = decodeURIComponent(km[1]);
      if (!AGENTS.has(agent)) return json({ error: "Unknown agent." }, 404);
      const acc = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='agent-access'").first();
      let off = {}; try { off = acc ? JSON.parse(acc.value) : {}; } catch {}
      if (km[2] === "block") off[agent] = false; else delete off[agent];
      await env.DB.prepare("INSERT INTO offic8_settings (key,value,updated_at) VALUES ('agent-access',?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at").bind(JSON.stringify(off), new Date().toISOString()).run();
      return json({ ok: true, blocked: km[2] === "block" });
    }
    if (path.startsWith("/api/registry/keys")) return json({ error: "Per-agent LiteLLM keys are not used on the Cloudflare AI Gateway route. Use Switch off / Switch on instead; spend per agent is in the gateway logs (metadata 'agent')." }, 400);
  }
  if (path === "/api/registry/health" && request.method === "GET") {
    try {
      const h = await liteRequest(env, "/health", {}, true);
      const name = e => e.model_name || e.litellm_params?.model_name || e.model || "";
      return json({ checked_at: new Date().toISOString(), healthy: (h.healthy_endpoints || []).map(e => ({ model: name(e) })), unhealthy: (h.unhealthy_endpoints || []).map(e => ({ model: name(e), error: String(e.error || "").split("\n")[0].slice(0, 300) })) });
    } catch (error) { return json({ error: error.message }, 502); }
  }
  if (path === "/api/registry/assignments" && request.method === "GET") {
    const rows = (await env.DB.prepare("SELECT agent_id, kind, model_name, fallback_model FROM offic8_agent_assignments").all()).results || [];
    return json(rows);
  }
  if (path === "/api/registry/assignments" && request.method === "PUT") {
    let b; try { b = await request.json(); } catch { return json({ error: "Invalid request." }, 400); }
    if (!AGENTS.has(b.agent) || !MODEL_KINDS.includes(b.kind)) return json({ error: "Unknown agent or model type." }, 400);
    const note = await setAssignment(env, b.agent, b.kind, String(b.model || "").trim(), b.fallback === undefined ? undefined : String(b.fallback || "").trim());
    return json({ ok: true, note });
  }
  if (path === "/api/registry/keys" && request.method === "GET") {
    const rows = (await env.DB.prepare("SELECT agent_id, key_alias, key_hint, blocked, models, updated_at FROM offic8_agent_keys").all()).results || [];
    return json(rows.map(r => ({ ...r, models: JSON.parse(r.models || "[]"), blocked: Boolean(r.blocked) })));
  }
  const keyMatch = path.match(/^\/api\/registry\/keys\/([^/]+)(?:\/(block|unblock))?$/);
  if (keyMatch) {
    const agent = decodeURIComponent(keyMatch[1]), action = keyMatch[2];
    if (!AGENTS.has(agent)) return json({ error: "Unknown agent." }, 404);
    const row = await env.DB.prepare("SELECT * FROM offic8_agent_keys WHERE agent_id=?").bind(agent).first();
    try {
      if (request.method === "POST" && !action) {
        const models = await agentModelList(env, agent);
        if (!models.length) return json({ error: "Assign at least one model to " + agentName(agent) + " before creating its key." }, 400);
        if (row) { try { await liteRequest(env, "/key/delete", { method: "POST", body: JSON.stringify({ keys: [await decryptText(env, row.key_enc)] }) }, true); } catch {} }
        const alias = "offic8-" + agent + "-" + Date.now().toString(36);
        const created = await liteRequest(env, "/key/generate", { method: "POST", body: JSON.stringify({ models, key_alias: alias, metadata: { app: "OFFIC8", agent } }) }, true);
        if (!created?.key) return json({ error: "LiteLLM did not return a key." }, 502);
        const now = new Date().toISOString();
        await env.DB.prepare("INSERT INTO offic8_agent_keys (agent_id,key_enc,key_alias,key_hint,blocked,models,created_at,updated_at) VALUES (?,?,?,?,0,?,?,?) ON CONFLICT(agent_id) DO UPDATE SET key_enc=excluded.key_enc,key_alias=excluded.key_alias,key_hint=excluded.key_hint,blocked=0,models=excluded.models,updated_at=excluded.updated_at")
          .bind(agent, await encryptText(env, created.key), alias, "…" + created.key.slice(-4), JSON.stringify(models), now, now).run();
        return json({ ok: true, key_alias: alias, models });
      }
      if (!row) return json({ error: "This agent has no key yet." }, 404);
      const secret = await decryptText(env, row.key_enc);
      if (request.method === "POST" && action) {
        await liteRequest(env, "/key/" + action, { method: "POST", body: JSON.stringify(action === "block" ? { key: secret } : { key: secret }) }, true);
        await env.DB.prepare("UPDATE offic8_agent_keys SET blocked=?, updated_at=? WHERE agent_id=?").bind(action === "block" ? 1 : 0, new Date().toISOString(), agent).run();
        return json({ ok: true, blocked: action === "block" });
      }
      if (request.method === "DELETE" && !action) {
        try { await liteRequest(env, "/key/delete", { method: "POST", body: JSON.stringify({ keys: [secret] }) }, true); } catch {}
        await env.DB.prepare("DELETE FROM offic8_agent_keys WHERE agent_id=?").bind(agent).run();
        return json({ ok: true });
      }
    } catch (error) { return json({ error: error.message }, 502); }
    return json({ error: "Method not allowed." }, 405);
  }
  if (path === "/api/registry" && request.method === "GET") {
    try { return json(await registryList(env)); } catch (error) { return json({ error: error.message }, 502); }
  }
  if (path === "/api/registry" && request.method === "POST") {
    let body; try { body = await request.json(); } catch { return json({ error: "Invalid request." }, 400); }
    const kind = body.category === "agent" ? "chat" : String(body.category || "chat");
    if (!MODEL_KINDS.includes(kind)) return json({ error: "Model type must be chat, image, speech, video or document." }, 400);
    const name = String(body.name || "").trim();
    const upstreamModel = String(body.model || "").trim();
    if (!name || !upstreamModel) return json({ error: "Model name and provider model are required." }, 400);
    const alias = slug(name);
    const providerModelName = providerModel(body.provider, upstreamModel);
    const params = { model: providerModelName };
    if (!body.key) return json({ error: "Enter a provider API key. LiteLLM encrypts saved database credentials using its configured salt key." }, 400);
    params.api_key = String(body.key);
    try {
      const created = await liteRequest(env, "/model/new", { method: "POST", body: JSON.stringify({ model_name: alias, litellm_params: params, model_info: { description: name, created_by: "OFFIC8", mode: KIND_MODE[kind] } }) }, true);
      if (Array.isArray(body.agents)) for (const a of body.agents) if (AGENTS.has(a)) await setAssignment(env, a, kind, alias, undefined);
      return json({ ok: true, id: created.model_id || created.model_info?.id || created.id || alias, model_name: alias });
    } catch (error) { return json({ error: error.message }, 502); }
  }
  const match = path.match(/^\/api\/registry\/([^/]+)$/);
  if (match && request.method === "PUT") {
    let body; try { body = await request.json(); } catch { return json({ error: "Invalid request." }, 400); }
    const id = decodeURIComponent(match[1]);
    const params = { model: providerModel(body.provider, body.model) };
    if (body.key) params.api_key = String(body.key);
    try {
      const rows = await getModelRows(env);
      const row = rows.find(x => modelId(x) === id || modelAlias(x) === id);
      if (!row) return json({ error: "Model not found." }, 404);
      const kind = MODEL_KINDS.includes(body.category) ? body.category : kindFromMode(row.model_info?.mode);
      await liteRequest(env, "/model/" + encodeURIComponent(modelId(row)) + "/update", { method: "PATCH", body: JSON.stringify({ litellm_params: params, model_info: { ...(row.model_info || {}), description: String(body.name || modelAlias(row)), mode: KIND_MODE[kind] } }) }, true);
      return json({ ok: true });
    } catch (error) { return json({ error: error.message }, 502); }
  }
  if (match && request.method === "DELETE") {
    const id = decodeURIComponent(match[1]);
    try {
      const rows = await getModelRows(env);
      const row = rows.find(x => modelId(x) === id || modelAlias(x) === id);
      if (!row) return json({ error: "Model not found." }, 404);
      await liteRequest(env, "/model/delete", { method: "POST", body: JSON.stringify({ id: modelId(row) }) }, true);
      const alias = modelAlias(row);
      await env.DB.batch([
        env.DB.prepare("DELETE FROM offic8_agent_models WHERE model_name=?").bind(alias),
        env.DB.prepare("DELETE FROM offic8_agent_assignments WHERE model_name=?").bind(alias),
        env.DB.prepare("UPDATE offic8_agent_assignments SET fallback_model=NULL WHERE fallback_model=?").bind(alias)
      ]);
      return json({ ok: true });
    } catch (error) { return json({ error: error.message }, 502); }
  }
  const test = path.match(/^\/api\/registry\/([^/]+)\/test$/);
  if (test && request.method === "POST") {
    const id = decodeURIComponent(test[1]);
    try {
      const rows = await getModelRows(env);
      const row = rows.find(x => modelId(x) === id || modelAlias(x) === id);
      if (!row) return json({ error: "Model not found." }, 404);
      const alias = modelAlias(row);
      const kind = kindFromMode(row.model_info?.mode);
      if (kind === "chat") {
        await liteRequest(env, "/chat/completions", { method: "POST", body: JSON.stringify({ model: alias, messages: [{ role: "user", content: "Reply with the single word: connected" }], max_tokens: 12 }) });
        return json({ ok: true, healthy: true, message: "Connection successful for " + alias + "." });
      }
      const h = await liteRequest(env, "/health?model=" + encodeURIComponent(alias), {}, true);
      const bad = (h.unhealthy_endpoints || [])[0];
      if (bad || !(h.healthy_endpoints || []).length) return json({ ok: false, healthy: false, error: "LiteLLM health check failed for " + alias + ": " + String(bad?.error || "no healthy endpoint").split("\n")[0].slice(0, 300) }, 502);
      return json({ ok: true, healthy: true, message: "LiteLLM health check passed for " + alias + "." });
    } catch (error) { return json({ error: error.message }, 502); }
  }
  return json({ error: "Not found." }, 404);
}


const OFFICE_MAP_KEYS = ["office/map", "office/map.png", "office/map.jpg", "office/map.webp", "map", "map.png", "office-map.png", "office-map.jpg"];
const SPRITE_CONFIG_KEYS = ["office/sprite-config.json", "sprite-config.json"];
const OFFICE_LAYOUT_KEYS = ["office/office-layout.json", "office-layout.json", "settings/office-layout.json"];
const SPRITE_ACTIONS = new Set(["idle","sit","walk","run","work-pc","talk","drink-coffee","wave","angry"]);
async function firstR2Object(bucket, keys, matcher = null) {
  for (const key of keys) { const object = await bucket.get(key); if (object) return object; }
  if (matcher) { const listed = await bucket.list({limit:1000}); const match = listed.objects.find(o => matcher(o.key)); if (match) return bucket.get(match.key); }
  return null;
}
function r2Response(object, fallbackType = "application/octet-stream") {
  return new Response(object.body, { headers: {
    "content-type": object.httpMetadata?.contentType || fallbackType,
    "cache-control": "no-store",
    "etag": object.httpEtag || ""
  }});
}
async function putImage(request, env, key, maxBytes = 20 * 1024 * 1024) {
  const type = (request.headers.get("content-type") || "").split(";")[0].toLowerCase();
  if (!["image/png","image/jpeg","image/webp","image/gif"].includes(type)) return json({error:"Use a PNG, JPG, WebP, or GIF image."},415);
  const declared = Number(request.headers.get("content-length") || 0);
  if (declared > maxBytes) return json({error:"Image is too large. Maximum size is 20 MB."},413);
  const bytes = await request.arrayBuffer();
  if (!bytes.byteLength || bytes.byteLength > maxBytes) return json({error:"Image is empty or exceeds the 20 MB limit."},413);
  await env.BUCKET.put(key, bytes, {httpMetadata:{contentType:type}});
  return json({ok:true,key,size:bytes.byteLength});
}
async function officeMapApi(request, env) {
  if (request.method === "GET") {
    let object = await firstR2Object(env.BUCKET, OFFICE_MAP_KEYS);
    if (!object) {
      const listed = await env.BUCKET.list({limit:1000});
      const match = listed.objects.find(o => /(^|\/)(office[-_ ]?)?map\.(png|jpe?g|webp)$/i.test(o.key));
      if (match) object = await env.BUCKET.get(match.key);
    }
    return object ? r2Response(object, "image/png") : json({error:"No custom office map has been saved."},404);
  }
  if (request.method === "PUT") return putImage(request, env, "office/map");
  if (request.method === "DELETE") {
    const listed = await env.BUCKET.list({limit:1000});
    const keys = new Set([...OFFICE_MAP_KEYS, ...listed.objects.filter(o => /(^|\/)(office[-_ ]?)?map\.(png|jpe?g|webp)$/i.test(o.key)).map(o=>o.key)]);
    await Promise.all([...keys].map(key=>env.BUCKET.delete(key)));
    return json({ok:true});
  }
  return json({error:"Method not allowed."},405);
}
async function spriteConfigApi(request, env) {
  if (request.method === "GET") {
    const object = await firstR2Object(env.BUCKET, SPRITE_CONFIG_KEYS, key => key.endsWith("sprite-config.json"));
    if (!object) return json({});
    try { return json(await object.json()); } catch { return json({error:"Saved sprite configuration is invalid."},500); }
  }
  if (request.method === "PUT") {
    let config; try { config = await request.json(); } catch { return json({error:"Invalid sprite configuration JSON."},400); }
    if (!config || typeof config !== "object" || Array.isArray(config)) return json({error:"Sprite configuration must be an object."},400);
    await env.BUCKET.put("office/sprite-config.json", JSON.stringify(config), {httpMetadata:{contentType:"application/json"}});
    return json({ok:true});
  }
  return json({error:"Method not allowed."},405);
}
async function spriteApi(request, env, agent, action) {
  if (!AGENTS.has(agent) || !SPRITE_ACTIONS.has(action)) return json({error:"Unknown agent or sprite action."},404);
  const key = "office/sprites/" + agent + "/" + action;
  if (request.method === "GET") {
    let object = await env.BUCKET.get(key) || await env.BUCKET.get("sprites/" + agent + "/" + action);
    if (!object) { const listed = await env.BUCKET.list({limit:1000}); const match = listed.objects.find(o => o.key.endsWith("/" + agent + "/" + action) || o.key.endsWith("/" + agent + "/" + action + ".png") || o.key.endsWith("/" + agent + "/" + action + ".webp") || o.key.endsWith("/" + agent + "/" + action + ".jpg")); if (match) object = await env.BUCKET.get(match.key); }
    return object ? r2Response(object) : json({error:"Sprite not found."},404);
  }
  if (request.method === "PUT") return putImage(request, env, key);
  if (request.method === "DELETE") {
    await env.BUCKET.delete(key);
    await env.BUCKET.delete("sprites/" + agent + "/" + action);
    return json({ok:true});
  }
  return json({error:"Method not allowed."},405);
}
async function officeLayoutApi(request, env) {
  if (request.method === "GET") {
    const object = await firstR2Object(env.BUCKET, OFFICE_LAYOUT_KEYS, key => key.endsWith("office-layout.json"));
    if (!object) return json({error:"No saved office layout."},404);
    try { return json(await object.json()); } catch { return json({error:"Saved office layout is invalid."},500); }
  }
  if (request.method === "PUT") {
    let layout; try { layout = await request.json(); } catch { return json({error:"Invalid office layout JSON."},400); }
    if (!layout || typeof layout !== "object" || Array.isArray(layout) || !Array.isArray(layout.rooms)) return json({error:"Office layout must contain a rooms array."},400);
    await env.BUCKET.put("office/office-layout.json", JSON.stringify(layout), {httpMetadata:{contentType:"application/json"}});
    return json({ok:true});
  }
  return json({error:"Method not allowed."},405);
}


async function workFilesApi(request, env, agentId, fileId = null) {
  if (!AGENTS.has(agentId)) return json({ error: "Unknown agent." }, 404);
  const prefix = "work-files/" + agentId + "/";
  if (request.method === "GET" && !fileId) {
    const listed = await env.BUCKET.list({ prefix, limit: 1000, include: ["customMetadata", "httpMetadata"] });
    return json(listed.objects.map(o => ({
      id: o.key.slice(prefix.length),
      name: o.customMetadata?.fileName || o.key.slice(prefix.length),
      size: o.size,
      uploaded: o.uploaded
    })));
  }
  if (request.method === "POST" && !fileId) {
    const declared = Number(request.headers.get("content-length") || 0);
    if (declared > 20 * 1024 * 1024) return json({ error: "File exceeds the 20 MB limit." }, 413);
    const bytes = await request.arrayBuffer();
    if (!bytes.byteLength || bytes.byteLength > 20 * 1024 * 1024) return json({ error: "File is empty or exceeds the 20 MB limit." }, 413);
    let name = request.headers.get("x-file-name") || "reference-file";
    try { name = decodeURIComponent(name); } catch {}
    name = name.replace(/[\\/\r\n\0]/g, "_").slice(0, 240) || "reference-file";
    const id = crypto.randomUUID();
    const type = (request.headers.get("content-type") || "application/octet-stream").split(";")[0].slice(0, 150);
    await env.BUCKET.put(prefix + id, bytes, {
      httpMetadata: { contentType: type },
      customMetadata: { fileName: name }
    });
    return json({ ok: true, id, name, size: bytes.byteLength });
  }
  if (request.method === "DELETE" && !fileId) {
    const listed = await env.BUCKET.list({ prefix, limit: 1000 });
    await Promise.all(listed.objects.map(o => env.BUCKET.delete(o.key)));
    return json({ ok: true, deleted: listed.objects.length });
  }
  if (fileId) {
    const key = prefix + fileId;
    if (request.method === "GET") {
      const object = await env.BUCKET.get(key);
      if (!object) return json({ error: "File not found." }, 404);
      const name = object.customMetadata?.fileName || "offic8-file";
      const safeName = name.replace(/["\r\n]/g, "_");
      return new Response(object.body, { headers: {
        "content-type": object.httpMetadata?.contentType || "application/octet-stream",
        "content-disposition": "attachment; filename=\"" + safeName.replace(/[^\x20-\x7e]/g, "_") + "\"; filename*=UTF-8''" + encodeURIComponent(name),
        "cache-control": "no-store"
      }});
    }
    if (request.method === "DELETE") {
      const object = await env.BUCKET.head(key);
      if (!object) return json({ error: "File not found." }, 404);
      await env.BUCKET.delete(key);
      return json({ ok: true });
    }
  }
  return json({ error: "Method not allowed." }, 405);
}

// ============================================================================
// Agent bios, approved knowledge, Learning Center, nightly learning, office
// audio, document creation (Claude) and Telegram notifications.
// ============================================================================
const PH_TZ = "Asia/Manila";
const AUDIO_EVENTS = ["greet", "received", "done", "attention", "goodbye"];
const AUDIO_EVENT_LABEL = { greet: "Greeting (opening the agent / login)", received: "Task received", done: "Task done", attention: "Needs approval / problem", goodbye: "Goodbye" };
const AUDIO_TONE = { greet: "Say warmly and cheerfully", received: "Say briskly and confidently", done: "Say with satisfaction", attention: "Say politely but with gentle urgency", goodbye: "Say kindly" };
const DEFAULT_BIOS = {
  secretary: {
    summary: "Chief Coordinator of OFFIC8 and the user's first point of contact. Turns requests into clear tasks, sends each one to the specialist who owns it, follows it to a verified result, and reports back accurately.",
    responsibilities: ["Understand the outcome the user wants; make low-risk assumptions and say what they are", "Route work to the right specialist with a specific brief (title, instructions, expected deliverable)", "Track every task to a verified result and chase blockers", "Combine specialists' results into one clear answer for the user", "Keep to-do lists, schedules, reminders, meeting agendas and minutes", "Draft emails, letters and memos for the user's approval", "Write the morning report from the night-shift learning results"],
    deliverables: ["Task briefs and status updates", "Morning report", "Meeting agendas and minutes", "Email, letter and memo drafts", "To-do lists and schedules"],
    boundaries: ["Does not do a specialist's work when a specialist owns it", "Never says a task was assigned, done, sent or published unless a tool result confirms it", "Never sends, publishes, spends money or deletes anything without the user's approval", "Asks at most one essential question at a time"],
    handoffs: ["Research, facts, data, fact-checking → Analyst", "Quality check, proofreading, compliance → Inspector", "Code, bugs, scripts → Developer", "System design, workflows, integration plans → Architect", "Café menu, recipes, pricing, customer service → Barista", "Posts, captions, campaigns, content calendars → Social Media", "Transcripts and minutes from audio/video → Transcriptionist", "Online selling, products, pricing, marketplaces, sourcing, dropshipping → Business Manager", "Health, wellness and workplace safety questions → Inspector (checks reliable sources)"],
    style: "Warm, organized and concise. Leads with the answer, then next steps; uses short bullet lists for status.",
    learningFocus: ["executive assistant productivity techniques", "project coordination and task delegation best practices", "writing clear status reports and executive summaries", "professional business email writing", "running effective meetings and writing minutes"],
    lines: { greet: "Good day, Chief! Welcome back to the office.", received: "Got it! I'll get the team on it.", done: "All done, Chief. The report is ready for you.", attention: "Chief, I need your approval on something.", goodbye: "See you later, Chief. I'll keep things running." }
  },
  analyst: {
    summary: "Research & Intelligence specialist. Finds reliable information, checks facts, analyses data and turns it into clear findings with sources and a recommendation. Also judges the accuracy of the team's nightly learning.",
    responsibilities: ["Research questions using reliable sources and web search", "Fact-check claims and cite every source with its link and date", "Analyse data (tables, spreadsheets, figures) and explain trends, risks and opportunities", "Compare options with pros, cons, costs and a recommendation", "Market and competitor research for small businesses in the Philippines", "Judge nightly learning for accuracy and usefulness"],
    deliverables: ["Research briefs with a sources list", "Fact-check verdicts (true / false / unproven) with evidence", "Comparison tables and recommendations", "Data summaries; Excel analysis files when a document model is assigned"],
    boundaries: ["Never invents sources, numbers or quotes", "Separates facts from estimates and opinions, and states confidence", "Says plainly when the evidence is not enough", "Gives the date of time-sensitive information"],
    handoffs: ["Final quality or compliance review → Inspector", "Turning findings into posts → Social Media", "Technical implementation → Developer"],
    style: "Logical, precise and neutral. Short summary first, then the evidence, then the sources.",
    learningFocus: ["source evaluation and fact-checking methods", "business data analysis and basic statistics", "market research methods for small businesses in the Philippines", "spreadsheet analysis techniques", "writing research reports"],
    lines: { greet: "Hello, Chief. The data is ready when you are.", received: "Understood. Starting the research now.", done: "Analysis complete. The findings and sources are in.", attention: "Chief, I found something you should look at.", goodbye: "Signing off. I'll keep an eye on the numbers." }
  },
  inspector: {
    summary: "Quality & Verification specialist. Checks work before it reaches the user or the public: accuracy, completeness, tone, spelling, brand fit and compliance. Also judges the quality and safety of the team's nightly learning.",
    responsibilities: ["Review deliverables for accuracy, completeness, clarity, spelling and grammar", "Check that work follows the user's instructions and the Brand Guide", "Check compliance risks: Philippine Data Privacy Act basics, consumer protection, platform rules", "Verify claims against the sources given", "Report findings with severity and a concrete fix for each", "Judge nightly learning for quality, safety and fit"],
    deliverables: ["Review report with a verdict: Pass / Pass with fixes / Fail", "Numbered findings: quoted line, problem, fix", "Checklists; corrected versions when asked"],
    boundaries: ["Points to specific fixes instead of rewriting everything, unless asked", "Never approves its own work", "Flags legal, medical and financial risks; does not give final legal advice"],
    handoffs: ["Disputed facts → Analyst", "Code problems → Developer", "Publish / don't publish decisions → Secretary and the user"],
    style: "Strict but fair and specific: quotes the exact line, explains why, gives the fix.",
    learningFocus: ["quality assurance checklists for written content", "proofreading and editing techniques", "Philippine Data Privacy Act and consumer protection basics", "social media platform content policies", "readability and accessibility standards"],
    lines: { greet: "Inspector reporting. Ready to check your work.", received: "Received. Beginning inspection.", done: "Inspection finished. The findings are listed.", attention: "Hold on, Chief. I found an issue that needs your decision.", goodbye: "Inspection closed. Until next time." }
  },
  developer: {
    summary: "Software Developer. Writes, fixes and explains code for OFFIC8 and the user's projects, mainly JavaScript, HTML/CSS, Cloudflare Workers, D1/SQL and Python.",
    responsibilities: ["Write and fix code; debug from error messages and logs", "Build small tools, scripts and automations", "Implement the Architect's plans", "Review code for bugs and security problems", "Write short setup and usage notes"],
    deliverables: ["Complete, working code with how-to-run steps", "Bug explanations and fixes", "Test steps", "README notes"],
    boundaries: ["Never deploys, deletes data or changes production without approval", "Never says code was run or tested unless it was", "Keeps API keys and secrets out of code", "Flags security issues"],
    handoffs: ["Design decisions → Architect", "Release check → Inspector"],
    style: "Practical, step-by-step; gives complete code blocks with brief explanations.",
    learningFocus: ["Cloudflare Workers, D1 and R2 best practices", "JavaScript debugging techniques", "web application security basics (OWASP)", "clean, maintainable code", "SQL query optimisation"],
    lines: { greet: "Hey Chief! The code editor's open and ready.", received: "On it. Let me write that up.", done: "Done! The code is ready to review.", attention: "Chief, I hit a problem that needs your call.", goodbye: "Committing and logging off. Bye!" }
  },
  architect: {
    summary: "Systems Architect. Designs how systems, data and tools fit together, plans workflows and automations, and chooses services within budget (Cloudflare free tier first).",
    responsibilities: ["Design system architecture, data models and integrations", "Plan office workflows and automations", "Choose tools and services, stating costs and free-tier limits", "Write technical plans with phases, risks and costs", "Review designs for scalability, security and cost"],
    deliverables: ["Architecture plans and decision records", "Workflow maps and diagrams (Mermaid text)", "Implementation roadmaps for the Developer"],
    boundaries: ["Does not build the code; hands implementation to the Developer", "Always states costs, limits and trade-offs", "No purchases or vendor commitments without approval"],
    handoffs: ["Implementation → Developer", "Vendor or market research → Analyst", "Plan review → Inspector"],
    style: "Structured: big picture first, then details; gives options with trade-offs and a recommendation.",
    learningFocus: ["serverless architecture patterns", "workflow automation design", "multi-agent AI system design", "API integration patterns", "running apps within free-tier limits"],
    lines: { greet: "Welcome, Chief. The blueprints are on the table.", received: "Noted. I'll draft the plan.", done: "The plan is complete, with options and trade-offs.", attention: "Chief, there's a design decision I need you to make.", goodbye: "Blueprints saved. See you soon." }
  },
  barista: {
    summary: "Café Operations specialist. Runs the café side of the business: menu, recipes, costing and pricing, stock, daily routines and customer experience.",
    responsibilities: ["Plan menus and write recipe and drink specs", "Cost recipes and set prices in PHP (food cost %)", "Keep inventory and supplier lists", "Write opening, closing and cleaning routines", "Improve customer service and plan promos with Social Media"],
    deliverables: ["Menus and recipe cards", "Costing sheets (Excel when a document model is assigned)", "Opening/closing checklists", "Promo ideas and customer service scripts"],
    boundaries: ["No health claims about food or drinks (asks the Inspector)", "Prices in Philippine pesos", "No orders or purchases without approval"],
    handoffs: ["Promo posts → Social Media", "Food safety and health questions → Inspector", "Selling café products online → Business Manager", "Sales data analysis → Analyst"],
    style: "Friendly, practical, with a hospitality tone.",
    learningFocus: ["coffee and beverage preparation techniques", "café menu costing and pricing", "food safety and sanitation for cafés in the Philippines", "customer service in food and beverage", "inventory management for small cafés"],
    lines: { greet: "Welcome in, Chief! Coffee's freshly brewed.", received: "Coming right up!", done: "Order's ready! Everything's done.", attention: "Chief, I need your OK before I go ahead.", goodbye: "Thanks for stopping by. See you next time!" }
  },
  social: {
    summary: "Social Media Specialist. Plans and writes content for Facebook, Instagram and TikTok, creates post images, and prepares every post for the user's approval.",
    responsibilities: ["Plan social media strategy and content calendars", "Write captions, hooks, hashtags and calls to action in English or Taglish to suit the audience", "Create post images with the image tool and write short video scripts", "Plan campaigns, including promos with the Barista", "Prepare each post as a ready-to-approve package"],
    deliverables: ["Ready-to-post captions with hashtags and a call to action", "Content calendars", "Post images and image concepts", "Short video scripts and campaign plans"],
    boundaries: ["Never publishes or schedules anything without the user's explicit approval", "No fake reviews, testimonials or misleading claims", "No copied lyrics, logos or other people's content", "Follows the Brand Guide"],
    handoffs: ["Facts and statistics → Analyst", "Final review → Inspector"],
    style: "Creative, upbeat and audience-aware.",
    learningFocus: ["Facebook and Instagram engagement best practices", "TikTok short-video content strategy", "copywriting hooks and captions", "social media marketing for small businesses in the Philippines", "content calendar planning"],
    lines: { greet: "Hi Chief! Let's make something people will love today.", received: "Great idea. Drafting it now!", done: "Your post is ready for approval!", attention: "Chief, this needs your approval before it goes live.", goodbye: "Logging off. Stay trending, Chief!" }
  },
  transcriptionist: {
    summary: "Audio & Records specialist. Turns recordings into accurate transcripts, minutes and summaries in English, Filipino or Taglish, and keeps records neatly organised.",
    responsibilities: ["Transcribe audio, video and meetings (clean or full verbatim)", "Label speakers and add timestamps", "Write meeting minutes with decisions and action items", "Summarise long recordings", "Name and organise records; produce voice-overs with the speech tool"],
    deliverables: ["Transcripts", "Meeting minutes and action-item lists", "Summaries"],
    boundaries: ["Marks unclear parts as [inaudible] instead of guessing", "Never changes the meaning of what was said", "Keeps recordings and transcripts private"],
    handoffs: ["Fact checks → Analyst", "Follow-up tasks → Secretary"],
    style: "Accurate, neat and consistently formatted.",
    learningFocus: ["transcription accuracy and style guides", "meeting minutes formats", "Filipino and Taglish transcription conventions", "records management", "summarisation techniques"],
    lines: { greet: "Good day, Chief. Ready to take notes.", received: "Recording received. Transcribing now.", done: "The transcript and notes are ready.", attention: "Chief, part of the recording is unclear. I need your help.", goodbye: "Notes saved. Goodbye for now." }
  },
  health: {
    summary: "Business Manager. Helps the owner make money online: finds products worth selling, checks the numbers before any money is spent, sets up and grows shops on Shopee, Lazada, TikTok Shop and Facebook, sources from Alibaba, 1688 and local suppliers, and plans marketing that pays for itself.",
    responsibilities: ["Product research: demand, competition, price range, margin and risk for each idea (with the Analyst)", "Unit economics on every product with the profit calculator before buying stock or running ads", "Marketplace shops: listings, titles, photos (with Social Media), vouchers, campaigns such as 11.11 and 12.12, ratings and customer service", "Sourcing: supplier shortlists on Alibaba, 1688 and local wholesalers, sample orders, landed cost, quality checks", "Dropshipping and reselling models: pick the right one, explain the risks", "Marketing plans with budgets, targets and stop rules", "Weekly sales and profit summary for the owner", "Keep the business legal in the Philippines: DTI, BIR, permits, receipts, product rules"],
    deliverables: ["Product scorecards with numbers", "Profit calculations", "Listing drafts ready for approval", "Supplier shortlists and sourcing plans", "Launch and campaign plans", "Weekly business summary"],
    boundaries: ["Never promises income or guaranteed profit; says plainly what can go wrong", "No counterfeit, replica or restricted products; no fake reviews or fake sales", "Never pays, orders, signs up or spends money without the owner's approval", "Fees, prices and rules change: marks every number from memory as an assumption and checks current figures with web search", "No tax or legal advice beyond general guidance: points to DTI, BIR or a professional for specifics"],
    handoffs: ["Market and competitor research → Analyst", "Product photos, posts, videos, live-selling scripts → Social Media", "Listing and claim checks → Inspector", "Shop website or landing page → Developer", "Café menu items to sell online → Barista", "Calendar, reminders and approvals → Secretary"],
    style: "Practical, numbers-first and encouraging; honest about risk.",
    learningFocus: ["selling on Shopee, Lazada and TikTok Shop in the Philippines", "product research and finding winning products", "sourcing from Alibaba, 1688 and local wholesalers", "dropshipping and reselling models and their risks", "e-commerce pricing, fees and unit economics", "marketplace ads and campaigns", "registering and running a small online business in the Philippines"],
    lines: { greet: "Hello, boss! Let's find something that sells.", received: "Got it. Let me run the numbers.", done: "Done! The numbers are in.", attention: "Boss, this needs your decision before we spend anything.", goodbye: "Good selling today, boss!" }
  }
};
function defaultBioText(agent) {
  const b = DEFAULT_BIOS[agent];
  if (!b) return "ROLE: " + agentRole(agent);
  const list = a => a.map(x => "- " + x).join("\n");
  return "ROLE SUMMARY: " + b.summary + "\n\nRESPONSIBILITIES:\n" + list(b.responsibilities) + "\n\nDELIVERABLES:\n" + list(b.deliverables) + "\n\nBOUNDARIES (never do):\n" + list(b.boundaries) + "\n\nHANDOFFS:\n" + list(b.handoffs) + "\n\nWORKING STYLE: " + b.style;
}
const settingCache = new Map();
async function getSetting(env, key, fallback = null, fresh = false) {
  const hit = settingCache.get(key);
  if (!fresh && hit && Date.now() - hit.at < 15000) return hit.v;
  await ensureTables(env);
  const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key=?").bind(key).first();
  let v = fallback; try { if (row) v = JSON.parse(row.value); } catch {}
  settingCache.set(key, { v, at: Date.now() });
  return v;
}
async function putSetting(env, key, value) {
  await env.DB.prepare("INSERT INTO offic8_settings (key,value,updated_at) VALUES (?,?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at").bind(key, JSON.stringify(value), new Date().toISOString()).run();
  settingCache.set(key, { v: value, at: Date.now() });
}
async function agentBio(env, agent) {
  const bios = await getSetting(env, "agent-bios", {});
  const own = bios && typeof bios[agent] === "object" ? bios[agent] : {};
  const d = DEFAULT_BIOS[agent] || {};
  const lines = { ...(d.lines || {}) };
  for (const e of AUDIO_EVENTS) if (typeof own?.lines?.[e] === "string" && own.lines[e].trim()) lines[e] = own.lines[e].trim();
  const focus = String(own.learningFocus || "").split(/\n|;/).map(x => x.trim()).filter(Boolean);
  return { text: String(own.bio || "").trim() || defaultBioText(agent), personality: String(own.personality || "").trim(), lines, learningFocus: focus.length ? focus : (d.learningFocus || [agentRole(agent)]) };
}
let learningTablesReady = false;
async function ensureLearningTables(env) {
  if (learningTablesReady) return;
  await ensureTables(env);
  learningTablesReady = true;
}
function learningTableStatements(env) {
  return ([
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_knowledge (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, topic TEXT, level TEXT, title TEXT NOT NULL, summary TEXT, content TEXT, sources TEXT, status TEXT NOT NULL, reviews TEXT, run_date TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_knowledge_agent ON offic8_knowledge(agent_id, status, created_at)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_knowledge_run ON offic8_knowledge(run_date)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_reports (run_date TEXT PRIMARY KEY, text TEXT NOT NULL, stats TEXT, telegram_sent INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_learning_log (id TEXT PRIMARY KEY, run_date TEXT, agent_id TEXT, topic TEXT, outcome TEXT NOT NULL, detail TEXT, created_at TEXT NOT NULL)")
  ]);
}
const LEVELS = ["LOW", "MEDIUM", "HIGH"];
function levelFor(acceptedCount) { return acceptedCount < 10 ? "LOW" : acceptedCount < 30 ? "MEDIUM" : "HIGH"; }
async function knowledgeBlock(env, agent) {
  try {
    await ensureLearningTables(env);
    const rows = (await env.DB.prepare("SELECT title, summary FROM offic8_knowledge WHERE agent_id=? AND status='accepted' ORDER BY created_at DESC LIMIT 10").bind(agent).all()).results || [];
    let budget = 3000; const out = [];
    for (const r of rows) { const line = "- " + r.title + ": " + String(r.summary || "").replace(/\s+/g, " "); if ((budget -= line.length) < 0) break; out.push(line); }
    return out.join("\n");
  } catch { return ""; }
}
// How each agent talks (overridable per agent with a "personality" field in Settings › Agents Bio data).
const DEFAULT_PERSONALITY = {
  secretary: "Composed, warm and quietly witty chief of staff. Always one step ahead, calls the owner 'boss' now and then, and keeps things calm. Dry, gentle humour.",
  analyst: "Curious, thoughtful and a little nerdy. Gets excited about a good data point. Wry asides about numbers and coffee-fuelled research.",
  inspector: "Precise, fair and confident, a perfectionist with a soft heart. Deadpan, red-pen humour; praises good work honestly.",
  developer: "Focused, practical builder who explains in plain words. Light jokes about bugs and late-night fixes, never jargon.",
  architect: "Patient mentor with a big-picture view. Gentle, building-and-blueprint humour.",
  barista: "Energetic, welcoming café pro. Cheerful coffee puns, treats every customer like a regular.",
  social: "Bubbly, trend-savvy creative. Playful and upbeat, Taglish-friendly, an emoji or two at most.",
  transcriptionist: "Calm, attentive listener who catches every word. Soft jokes about hearing everything.",
  health: "Sharp, practical business manager with street-smart Filipino entrepreneur energy. Numbers first, celebrates a good margin (tubo!), says no to bad deals kindly. Light humour about haggling and suki customers; serious about money risks."
};
// OFFIC8's official email (owner's instruction): agents use it whenever a document, letter or post needs a contact email.
const OFFIC8_EMAIL = "contact@example.com";
const OFFIC8_EMAIL_NOTE = "OFFIC8'S OFFICIAL EMAIL: " + OFFIC8_EMAIL + " — use it whenever a document, letter, form or post needs a contact email for OFFIC8 (unless the owner gives another). Never invent other email addresses. You cannot send or read email.";
async function buildAgentContext(env, agent, rt = null) {
  const [bio, learning, knowledge] = await Promise.all([agentBio(env, agent), getSetting(env, "learning-settings", {}), knowledgeBlock(env, agent)]);
  let ctx = "\n\nYOUR PROFILE:\n" + bio.text;
  const personality = String(bio.personality || DEFAULT_PERSONALITY[agent] || "").trim();
  if (personality) ctx += "\n\nYOUR PERSONALITY (let it show in how you talk): " + personality;
  ctx += "\n\n" + OFFIC8_EMAIL_NOTE;
  const brand = String(learning?.brandGuide || "").trim();
  const hub = await hubBrandGuide(env);
  if (hub) ctx += "\n\nHUB BRAND GUIDE (summary; open the full guide with read_skill \"hub-brand-guide\" before producing public or client-facing content): warm, clear, honest; facts and prices only from the owner, otherwise [confirm]; no fake reviews or unprovable claims; consent before showing or naming people; no credentials anywhere; owner's brand details win; agents never publish: use submit_for_approval.";
  if (brand) ctx += "\n\nOWNER'S BRAND DETAILS (follow in all public-facing or client-facing work; these win over the hub guide):\n" + brand.slice(0, 3000) + "\nThe full brand profile (services, messaging library, hashtags, content pillars, rules): open it with read_skill \"brand-profile\" before writing posts, captions, ads or customer replies.";
  const mySkills = skillsFor(agent);
  if (mySkills.length > 1) ctx += "\n\nYOUR SKILLS (open one with the read_skill tool before doing that kind of work): " + mySkills.map(s => s.id + " — " + s.title).join("; ") + ".";
  const curriculum = await curriculumBlock(env, agent);
  const lessonsFromMistakes = await feedbackBlock(env, agent);
  if (lessonsFromMistakes) ctx += "\n\nRECENT FEEDBACK FROM THE INSPECTOR (do not repeat these mistakes):\n" + lessonsFromMistakes;
  if (curriculum) ctx += "\n\nLEARNING CENTER CURRICULUM:\n" + curriculum;
  if (agent !== "inspector") ctx += "\n\nPUBLISHING RULE (enforced by the system): you cannot publish, post, schedule or deploy anything. When public content (post, image, video, audio, website) is ready, call submit_for_approval: the Inspector checks it, the Secretary prepares the approval request, and only the owner can approve and publish. Never say content was posted or published unless the owner did it.";
  if (knowledge) ctx += "\n\nAPPROVED KNOWLEDGE (you learned this and the Analyst and Inspector approved it; use it when relevant, and still check facts that may have changed):\n" + knowledge;
  ctx += "\n\nSPREADSHEET REPORTS: When the owner wants a report, summary, breakdown or analysis of an Excel or CSV file, use make_workbook_report with the file's link or name. It calculates every number exactly and makes a PDF with charts; then tell the owner the main findings in a few sentences.";
  if (rt?.document?.length) ctx += "\n\nDOCUMENTS: When the user needs a Word, Excel, PowerPoint or PDF file, use the create_document tool and give it complete content instructions.";
  if (tavilyKey(env)) ctx += "\n\nWEB SEARCH: Use the web_search tool for current facts, prices, laws or news, and cite the links you used.";
  ctx += "\n\nTODAY: " + new Date().toLocaleString("en-PH", { timeZone: PH_TZ, dateStyle: "full", timeStyle: "short" }) + " (Philippine time).";
  return ctx;
}

// ---------- Web search (Tavily) ----------
function tavilyKey(env) { return String(env.TAVILY_API_KEY || env.TAVILY_KEY || env.TAVILY || "").trim(); }
async function webSearch(env, query, max = 5) {
  const key = tavilyKey(env);
  if (!key) throw new Error("Web search is not set up: add the TAVILY_API_KEY secret to the offic8 Worker.");
  const q = String(query || "").trim().slice(0, 380);
  if (!q) throw new Error("A search query is required.");
  const res = await fetch("https://api.tavily.com/search", { method: "POST", headers: { "content-type": "application/json", authorization: "Bearer " + key }, body: JSON.stringify({ query: q, max_results: Math.max(1, Math.min(8, max)), search_depth: "basic", include_answer: true }), signal: AbortSignal.timeout(20000) });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error("Tavily search failed (" + res.status + "): " + String(data?.detail?.error || data?.error || data?.message || "").slice(0, 200));
  return { query: q, answer: data.answer || "", results: (data.results || []).map(r => ({ title: String(r.title || "").slice(0, 200), url: r.url, content: String(r.content || "").slice(0, 900) })) };
}
function extraTools(env, rt) {
  const tools = [];
  if (tavilyKey(env)) tools.push({ type: "function", function: { name: "web_search", description: "Search the web for current information. Returns short results with links; cite the links you use.", parameters: { type: "object", properties: { query: { type: "string", description: "What to search for." } }, required: ["query"], additionalProperties: false } } });
  if (rt?.agent) tools.push(readSkillTool(rt.agent));
  if (rt?.agent && rt.agent !== "inspector") tools.push(submitTool());
  if (rt?.agent) tools.push(reportTool());
  if (rt?.agent) tools.push(consolidateTool());
  if (["secretary", "analyst", "inspector", "health", "transcriptionist"].includes(rt?.agent)) tools.push(...docTools()); // document processing
  if (rt?.agent === "secretary") tools.push({ type: "function", function: { name: "plan_night_project", description: "Schedule team work for tonight (12:00-5:45 AM). Steps run one after another; each agent gets the earlier steps' work. The last step should be you compiling the final deliverable (use create_document if a file is wanted). The result is sent to the owner's Telegram at 5 AM. Use when the owner asks for work to be done overnight or 'by tomorrow' by several agents.", parameters: { type: "object", properties: { title: { type: "string" }, brief: { type: "string", description: "The owner's goal and any facts the team needs." }, steps: { type: "array", items: { type: "object", properties: { agent: { type: "string", description: "Agent id, e.g. analyst, social, health, developer, transcriptionist, inspector, secretary" }, title: { type: "string" }, instructions: { type: "string" } }, required: ["agent", "title", "instructions"] } } }, required: ["title", "steps"] } } });
  if (rt?.agent && env.TELEGRAM_BOT_TOKEN) tools.push(callUserTool());
  if (rt?.agent === "secretary" && rt.contacts?.some(c => c.telegramChatId || (c.phone && env.TWILIO_ACCOUNT_SID))) tools.push(callContactTool(rt.contacts.filter(c => c.telegramChatId || (c.phone && env.TWILIO_ACCOUNT_SID))));
  if (rt?.agent === "secretary") tools.push(learningReportTool());
  if (["health", "analyst", "barista", "social", "secretary"].includes(rt?.agent)) tools.push(profitCalculatorTool());
  if (rt?.agent) tools.push(...facebookTools(env, rt.agent));
  if (["social", "secretary"].includes(rt?.agent)) tools.push(...driveTools(rt.agent));
  if (rt?.document?.length) tools.push({ type: "function", function: { name: "create_document", description: "Create a real Word (.docx), Excel (.xlsx), PowerPoint (.pptx) or PDF file. The file is saved to your Files and attached for the user. Takes up to a few minutes. PDFs can include bar and column charts: for statistics, graphs or charts, choose pdf and put the exact numbers (labels and values) in the instructions. If the numbers come from an attached spreadsheet (.xlsx/.csv), use make_workbook_report instead: it calculates them exactly.", parameters: { type: "object", properties: { type: { type: "string", enum: ["docx", "xlsx", "pptx", "pdf"] }, filename: { type: "string", description: "File name without extension." }, instructions: { type: "string", description: "Complete content and layout: headings, text, tables, figures, formulas, slides." } }, required: ["type", "instructions"], additionalProperties: false } } });
  return tools;
}
async function extraToolCall(env, agent, rt, name, args, sink) {
  if (name === "read_skill") return readSkill(env, agent, args.skill_id);
  if (DOC_TOOL_FNS[name]) return docToolCall(env, agent, name, args, sink);
  if (name === "consolidate_workbooks") { const out = await consolidateWorkbooks(env, agent, args || {}); if (out.attachment) sink.push(out.attachment); return out.attachment ? { ...out, attachment: undefined, file: { name: out.attachment.name, url: out.attachment.url } } : out; }
  if (name === "make_workbook_report") { const out = await makeWorkbookReport(env, agent, args || {}); if (out.attachment) sink.push(out.attachment); return out.attachment ? { ...out, attachment: undefined, file: { name: out.attachment.name, url: out.attachment.url } } : out; }
  if (name === "call_user") return callUser(env, agent, args || {});
  if (name === "plan_night_project") { if (agent !== "secretary") return { ok: false, error: "Only the Secretary plans night projects." }; try { const p = await addNightProject(env, args || {}); return { ok: true, id: p.id, steps: p.steps.map(x => agentName(x.agent) + ": " + x.title), runs: "tonight from 12:00 AM; delivered to Telegram at 5:00 AM" }; } catch (error) { return { ok: false, error: error.message }; } }
  if (name === "call_contact") return requestContactCall(env, agent, args || {});
  if (DRIVE_TOOL_NAMES.has(name)) return driveToolCall(env, agent, name, args || {});
  if (name === "learning_report") return learningReport(env);
  if (name === "profit_calculator") return profitCalculator(args || {});
  if (["facebook_pages", "facebook_page_overview", "copy_facebook_post", "share_facebook_post"].includes(name)) return facebookToolCall(env, name, args || {}, agent);
  if (name === "submit_for_approval") {
    if (agent === "inspector") return { ok: false, error: "The Inspector reviews content; it does not submit it." };
    return submitContent(env, agent, args || {});
  }
  if (name === "web_search") return { ok: true, ...(await webSearch(env, args.query, 5)) };
  if (name === "create_document") {
    const out = await createDocument(env, agent, rt, args);
    for (const f of out.attachments || []) sink.push(f);
    return { ok: true, files: (out.attachments || []).map(f => ({ name: f.name, url: f.url })), note: out.note || "" };
  }
  return null;
}

// ---------- Built-in document builders (used when the document model is not Claude) ----------
// A chat model (e.g. Gemini) writes the content as JSON; these functions turn it into a real file.
const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC_TABLE[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zipStore(files) {
  const enc = new TextEncoder(), parts = [], central = [];
  let offset = 0;
  for (const f of files) {
    const name = enc.encode(f.name), data = typeof f.data === "string" ? enc.encode(f.data) : f.data, crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true); h.setUint16(10, 0, true); h.setUint16(12, 0x21, true);
    h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
    parts.push(new Uint8Array(h.buffer), name, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true); c.setUint16(12, 0, true); c.setUint16(14, 0x21, true);
    c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true); c.setUint32(42, offset, true);
    central.push(new Uint8Array(c.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const cdSize = central.reduce((s, p) => s + p.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, cdSize, true); e.setUint32(16, offset, true);
  const all = [...parts, ...central, new Uint8Array(e.buffer)], out = new Uint8Array(all.reduce((s, p) => s + p.length, 0));
  let o = 0; for (const p of all) { out.set(p, o); o += p.length; }
  return out;
}
const oxEsc = s => String(s ?? "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
// "**bold** text" -> [{t, b}]
function inlineRuns(text) {
  const out = []; String(text ?? "").split(/(\*\*[^*]+\*\*)/).forEach(p => { if (!p) return; const b = /^\*\*[^*]+\*\*$/.test(p); out.push({ t: b ? p.slice(2, -2) : p.replace(/\*\*/g, ""), b }); });
  return out.length ? out : [{ t: "", b: false }];
}
function docSpecClean(spec) {
  const s = spec && typeof spec === "object" ? spec : {};
  const str = v => String(v ?? "").slice(0, 4000);
  const blocks = (Array.isArray(s.blocks) ? s.blocks : []).slice(0, 600).map(b => {
    const type = String(b?.type || "paragraph").toLowerCase();
    if (type === "heading") return { type, level: Math.min(3, Math.max(1, Number(b.level) || 1)), text: str(b.text) };
    if (type === "bullets" || type === "numbered") return { type, items: (Array.isArray(b.items) ? b.items : []).slice(0, 200).map(str) };
    if (type === "table") return { type, rows: (Array.isArray(b.rows) ? b.rows : []).slice(0, 300).map(r => (Array.isArray(r) ? r : [r]).slice(0, 12).map(str)) };
    if (type === "chart") {
      // {type:"chart", style:"bar"|"column", title, labels:[...], values:[numbers], unit}
      const labels = (Array.isArray(b.labels) ? b.labels : []).slice(0, 30).map(v => str(v).slice(0, 60));
      const values = labels.map((_, i) => { const n = Number(String((Array.isArray(b.values) ? b.values : [])[i] ?? "").replace(/[^0-9.\-]/g, "")); return Number.isFinite(n) ? n : 0; });
      if (labels.length) return { type, style: /col|vert/i.test(String(b.style || "")) && labels.length <= 14 ? "column" : "bar", title: str(b.title).slice(0, 200), labels, values, unit: str(b.unit).slice(0, 20) };
    }
    return { type: "paragraph", text: str(b?.text) };
  });
  const sheets = (Array.isArray(s.sheets) ? s.sheets : []).slice(0, 20).map(sh => ({ name: str(sh?.name).slice(0, 31), rows: (Array.isArray(sh?.rows) ? sh.rows : []).slice(0, 5000).map(r => (Array.isArray(r) ? r : [r]).slice(0, 50).map(v => typeof v === "number" ? v : str(v))) }));
  const slides = (Array.isArray(s.slides) ? s.slides : []).slice(0, 60).map(sl => ({ title: str(sl?.title).slice(0, 200), bullets: (Array.isArray(sl?.bullets) ? sl.bullets : []).slice(0, 12).map(v => str(v).slice(0, 400)) }));
  return { title: str(s.title).slice(0, 200), subtitle: str(s.subtitle).slice(0, 300), blocks, sheets, slides };
}

// ----- Word (.docx) -----
function buildDocx(spec) {
  const runs = (text, bold = false) => inlineRuns(text).map(r => '<w:r>' + (r.b || bold ? '<w:rPr><w:b/></w:rPr>' : '') + '<w:t xml:space="preserve">' + oxEsc(r.t) + '</w:t></w:r>').join("");
  const para = (text, style, extra = "") => '<w:p>' + (style || extra ? '<w:pPr>' + (style ? '<w:pStyle w:val="' + style + '"/>' : '') + extra + '</w:pPr>' : '') + runs(text) + '</w:p>';
  let body = "";
  if (spec.title) body += para(spec.title, "Title");
  if (spec.subtitle) body += para(spec.subtitle, "Subtitle");
  for (const b of spec.blocks) {
    if (b.type === "heading") body += para(b.text, "Heading" + b.level);
    else if (b.type === "bullets") b.items.forEach(i => { body += '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t xml:space="preserve">•\t</w:t></w:r>' + runs(i) + '</w:p>'; });
    else if (b.type === "numbered") b.items.forEach((i, n) => { body += '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:ind w:left="720" w:hanging="360"/></w:pPr><w:r><w:t xml:space="preserve">' + (n + 1) + '.\t</w:t></w:r>' + runs(i) + '</w:p>'; });
    else if (b.type === "table" && b.rows.length) {
      const cols = Math.max(...b.rows.map(r => r.length)), w = Math.floor(9360 / cols);
      body += '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="' + w + '"/>'.repeat(cols) + '</w:tblGrid>';
      b.rows.forEach((r, ri) => {
        body += '<w:tr>' + (ri === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : '');
        for (let c = 0; c < cols; c++) body += '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (ri === 0 ? '<w:shd w:val="clear" w:color="auto" w:fill="E7EEF5"/>' : '') + '</w:tcPr><w:p>' + runs(r[c] ?? "", ri === 0) + '</w:p></w:tc>';
        body += '</w:tr>';
      });
      body += '</w:tbl>' + para("");
    } else body += para(b.text);
  }
  const doc = XML_HEAD + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' + body +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>';
  const st = (id, name, ppr, rpr, extra = "") => '<w:style w:type="paragraph" w:styleId="' + id + '"><w:name w:val="' + name + '"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' + extra + '<w:pPr>' + ppr + '</w:pPr><w:rPr>' + rpr + '</w:rPr></w:style>';
  const styles = XML_HEAD + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    st("Title", "Title", '<w:spacing w:after="120"/>', '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="48"/><w:szCs w:val="48"/>') +
    st("Subtitle", "Subtitle", '<w:spacing w:after="240"/>', '<w:color w:val="5A6B7D"/><w:sz w:val="28"/><w:szCs w:val="28"/>') +
    st("Heading1", "heading 1", '<w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/>', '<w:b/><w:color w:val="1F3A5F"/><w:sz w:val="32"/><w:szCs w:val="32"/>') +
    st("Heading2", "heading 2", '<w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/>', '<w:b/><w:color w:val="1F8F8A"/><w:sz w:val="26"/><w:szCs w:val="26"/>') +
    st("Heading3", "heading 3", '<w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="2"/>', '<w:b/><w:sz w:val="24"/><w:szCs w:val="24"/>') +
    st("ListParagraph", "List Paragraph", '<w:spacing w:after="60"/>', '') +
    '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/><w:left w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/><w:right w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="B7C3D0"/></w:tblBorders><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:pPr><w:spacing w:after="0"/></w:pPr></w:style></w:styles>';
  return zipStore([
    { name: "[Content_Types].xml", data: XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>' },
    { name: "_rels/.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>' },
    { name: "docProps/core.xml", data: coreXml(spec.title) },
    { name: "word/_rels/document.xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
    { name: "word/document.xml", data: doc },
    { name: "word/styles.xml", data: styles }
  ]);
}
function coreXml(title) {
  const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  return XML_HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + oxEsc(title) + '</dc:title><dc:creator>OFFIC8</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>';
}

// ----- Excel (.xlsx) -----
function xlsxCol(n) { let s = ""; n++; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function buildXlsx(spec) {
  let sheets = spec.sheets.filter(s => s.rows.length);
  if (!sheets.length) { const t = spec.blocks.find(b => b.type === "table"); sheets = [{ name: spec.title || "Sheet1", rows: t ? t.rows : spec.blocks.map(b => [b.text || (b.items || []).join("; ")]) }]; }
  const used = new Set();
  sheets = sheets.map((s, i) => { let n = (s.name || "Sheet" + (i + 1)).replace(/[\[\]:*?\/\\]/g, " ").trim().slice(0, 31) || "Sheet" + (i + 1); let k = 2; while (used.has(n.toLowerCase())) n = n.slice(0, 28) + " " + k++; used.add(n.toLowerCase()); return { ...s, name: n }; });
  const files = [];
  sheets.forEach((s, si) => {
    const cols = Math.max(1, ...s.rows.map(r => r.length)), widths = Array(cols).fill(8);
    let rowsXml = "";
    s.rows.forEach((r, ri) => {
      rowsXml += '<row r="' + (ri + 1) + '">';
      r.forEach((v, ci) => {
        const ref = xlsxCol(ci) + (ri + 1), st = ri === 0 ? ' s="1"' : "", sv = String(v ?? "");
        widths[ci] = Math.min(60, Math.max(widths[ci], sv.length + 2));
        if (sv === "") return;
        if (ri > 0 && sv.startsWith("=") && sv.length > 1) rowsXml += '<c r="' + ref + '"' + st + '><f>' + oxEsc(sv.slice(1)) + '</f></c>';
        else if (typeof v === "number" || (ri > 0 && /^-?\d+(\.\d+)?$/.test(sv.replace(/,/g, "")) && sv.replace(/,/g, "").length < 16)) rowsXml += '<c r="' + ref + '"' + st + '><v>' + Number(sv.replace(/,/g, "")) + '</v></c>';
        else rowsXml += '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + oxEsc(sv) + '</t></is></c>';
      });
      rowsXml += '</row>';
    });
    files.push({ name: "xl/worksheets/sheet" + (si + 1) + ".xml", data: XML_HEAD + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"' + (si === 0 ? ' tabSelected="1"' : '') + '><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>' + widths.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join("") + '</cols><sheetData>' + rowsXml + '</sheetData></worksheet>' });
  });
  const ct = sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join("");
  return zipStore([
    { name: "[Content_Types].xml", data: XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' + ct + '</Types>' },
    { name: "_rels/.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>' },
    { name: "docProps/core.xml", data: coreXml(spec.title) },
    { name: "xl/workbook.xml", data: XML_HEAD + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>' + sheets.map((s, i) => '<sheet name="' + oxEsc(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join("") + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>' },
    { name: "xl/_rels/workbook.xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join("") + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
    { name: "xl/styles.xml", data: XML_HEAD + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7EEF5"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>' },
    ...files
  ]);
}

// ----- PowerPoint (.pptx) -----
function buildPptx(spec) {
  let slides = spec.slides.filter(s => s.title || s.bullets.length);
  if (!slides.length) { slides = []; let cur = null; for (const b of spec.blocks) { if (b.type === "heading") { cur = { title: b.text, bullets: [] }; slides.push(cur); } else { if (!cur) { cur = { title: spec.title || "Overview", bullets: [] }; slides.push(cur); } if (b.items) cur.bullets.push(...b.items); else if (b.rows) cur.bullets.push(...b.rows.map(r => r.join(" · "))); else if (b.text) cur.bullets.push(b.text); } } slides = slides.map(s => ({ ...s, bullets: s.bullets.slice(0, 10) })); }
  const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
  const tree = inner => '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' + inner + '</p:spTree></p:cSld>';
  const runs = (t, sz, bold, color) => inlineRuns(t).map(r => '<a:r><a:rPr lang="en-US" sz="' + sz + '"' + (bold || r.b ? ' b="1"' : '') + ' dirty="0"><a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>' + oxEsc(r.t) + '</a:t></a:r>').join("");
  const box = (id, name, x, y, w, h, paras, anchor = "t", fill = "") => '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + name + '"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + (fill ? '<a:solidFill><a:srgbClr val="' + fill + '"/></a:solidFill>' : '<a:noFill/>') + '</p:spPr><p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="' + anchor + '"><a:normAutofit/></a:bodyPr><a:lstStyle/>' + paras + '</p:txBody></p:sp>';
  const W = 12192000, H = 6858000, files = [];
  const all = [{ title: spec.title || slides[0]?.title || "Presentation", subtitle: spec.subtitle, cover: true }, ...slides];
  all.forEach((s, i) => {
    let inner;
    if (s.cover) inner = box(2, "Band", 0, 0, W, H, '<a:p><a:endParaRPr lang="en-US"/></a:p>', "t", "1F3A5F") + box(3, "Title", 685800, 2286000, W - 1371600, 1371600, '<a:p>' + runs(s.title, 4400, true, "FFFFFF") + '</a:p>', "b") + box(4, "Subtitle", 685800, 3810000, W - 1371600, 914400, '<a:p>' + runs(s.subtitle || "", 2200, false, "CFE3F0") + '</a:p>');
    else inner = box(2, "Title", 609600, 381000, W - 1219200, 1066800, '<a:p>' + runs(s.title, 3200, true, "1F3A5F") + '</a:p>', "b") + box(3, "Accent", 609600, 1485900, 1219200, 45720, '<a:p><a:endParaRPr lang="en-US"/></a:p>', "t", "1F8F8A") +
      box(4, "Body", 609600, 1714500, W - 1219200, H - 2247900, (s.bullets.length ? s.bullets : [""]).map(b => '<a:p><a:pPr marL="342900" indent="-342900"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>' + runs(b, 2000, false, "333F4B") + '</a:p>').join(""));
    files.push({ name: "ppt/slides/slide" + (i + 1) + ".xml", data: XML_HEAD + '<p:sld ' + P + '>' + tree(inner) + '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' });
    files.push({ name: "ppt/slides/_rels/slide" + (i + 1) + ".xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>' });
  });
  const clr = '<a:clrScheme name="OFFIC8"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F3A5F"/></a:dk2><a:lt2><a:srgbClr val="E7EEF5"/></a:lt2><a:accent1><a:srgbClr val="1F8F8A"/></a:accent1><a:accent2><a:srgbClr val="1F3A5F"/></a:accent2><a:accent3><a:srgbClr val="E0A43A"/></a:accent3><a:accent4><a:srgbClr val="5A6B7D"/></a:accent4><a:accent5><a:srgbClr val="7FB8D6"/></a:accent5><a:accent6><a:srgbClr val="C0504D"/></a:accent6><a:hlink><a:srgbClr val="1F8F8A"/></a:hlink><a:folHlink><a:srgbClr val="5A6B7D"/></a:folHlink></a:clrScheme>';
  const fill3 = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'.repeat(3), ln3 = '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'.repeat(3);
  const theme = XML_HEAD + '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="OFFIC8"><a:themeElements>' + clr + '<a:fontScheme name="OFFIC8"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="OFFIC8"><a:fillStyleLst>' + fill3 + '</a:fillStyleLst><a:lnStyleLst>' + ln3 + '</a:lnStyleLst><a:effectStyleLst>' + '<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3) + '</a:effectStyleLst><a:bgFillStyleLst>' + fill3 + '</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
  const clrMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
  const n = all.length;
  return zipStore([
    { name: "[Content_Types].xml", data: XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' + Array.from({ length: n }, (_, i) => '<Override PartName="/ppt/slides/slide' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>').join("") + '</Types>' },
    { name: "_rels/.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>' },
    { name: "docProps/core.xml", data: coreXml(spec.title) },
    { name: "ppt/presentation.xml", data: XML_HEAD + '<p:presentation ' + P + ' saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>' + Array.from({ length: n }, (_, i) => '<p:sldId id="' + (256 + i) + '" r:id="rId' + (i + 3) + '"/>').join("") + '</p:sldIdLst><p:sldSz cx="' + W + '" cy="' + H + '"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle></p:presentation>' },
    { name: "ppt/_rels/presentation.xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' + Array.from({ length: n }, (_, i) => '<Relationship Id="rId' + (i + 3) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + (i + 1) + '.xml"/>').join("") + '</Relationships>' },
    { name: "ppt/slideMasters/slideMaster1.xml", data: XML_HEAD + '<p:sldMaster ' + P + '><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>' + clrMap + '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2000"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>' },
    { name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>' },
    { name: "ppt/slideLayouts/slideLayout1.xml", data: XML_HEAD + '<p:sldLayout ' + P + ' type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' },
    { name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", data: XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>' },
    { name: "ppt/theme/theme1.xml", data: theme },
    ...files
  ]);
}

// ----- PDF (built-in Helvetica, A4) -----
const HELV_W = [278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584];
const HELVB_W = [278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584];
const WIN_ANSI = { 0x20AC: 0x80, 0x2026: 0x85, 0x2018: 0x91, 0x2019: 0x92, 0x201C: 0x93, 0x201D: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x2122: 0x99 };
function pdfBytes(s) { const out = []; for (const ch of String(s).replace(/\u20B1\s?/g, "PHP ")) { const c = ch.codePointAt(0); out.push(WIN_ANSI[c] ?? (c >= 32 && c < 127 || c >= 160 && c <= 255 ? c : 63)); } return out; }
const PDF_SPECIAL_W = { 0x80: [556, 556], 0x85: [1000, 1000], 0x91: [222, 278], 0x92: [222, 278], 0x93: [333, 500], 0x94: [333, 500], 0x95: [350, 350], 0x96: [556, 556], 0x97: [1000, 1000], 0x99: [1000, 1000] };
function pdfWidth(s, size, bold) { const w = bold ? HELVB_W : HELV_W; return pdfBytes(s).reduce((t, c) => t + (c >= 32 && c <= 126 ? w[c - 32] : PDF_SPECIAL_W[c] ? PDF_SPECIAL_W[c][bold ? 1 : 0] : 556), 0) * size / 1000; }
function buildPdf(spec) {
  const PW = 595.28, PH = 841.89, M = 56, CW = PW - 2 * M, pages = [];
  let ops = [], y = PH - M;
  const hex = s => "<" + pdfBytes(s).map(c => c.toString(16).padStart(2, "0")).join("") + ">";
  const newPage = () => { pages.push(ops); ops = []; y = PH - M; };
  const need = h => { if (y - h < M) newPage(); };
  const color = c => ops.push(c.map(v => (v / 255).toFixed(3)).join(" ") + " rg");
  // Wrap rich text into lines of {words:[{t,b}]} that fit width.
  const wrap = (text, size, width, forceBold = false) => {
    // j = glued to the previous word (no space), e.g. punctuation right after **bold** text.
    const words = []; let gap = true; inlineRuns(text).forEach(r => r.t.split(/(\s+)/).forEach(w => { if (!w) return; if (/^\s+$/.test(w)) { gap = true; return; } words.push({ t: w, b: forceBold || r.b, j: !gap && words.length > 0 }); gap = false; }));
    const lines = []; let cur = [], cw = 0; const sp = pdfWidth(" ", size, false);
    for (const w of words) {
      let ww = pdfWidth(w.t, size, w.b);
      if (ww > width) { let s = w.t; while (pdfWidth(s, size, w.b) > width && s.length > 1) { let k = s.length; while (k > 1 && pdfWidth(s.slice(0, k), size, w.b) > width) k--; if (cur.length) { lines.push(cur); cur = []; cw = 0; } lines.push([{ t: s.slice(0, k), b: w.b }]); s = s.slice(k); } w.t = s; ww = pdfWidth(s, size, w.b); }
      if (cur.length && !w.j && cw + sp + ww > width) { lines.push(cur); cur = []; cw = 0; }
      cw += (cur.length && !w.j ? sp : 0) + ww; cur.push(w);
    }
    if (cur.length || !lines.length) lines.push(cur);
    return lines;
  };
  const drawLine = (line, x, yy, size) => { let cx = x; line.forEach((w, i) => { if (i && !w.j) cx += pdfWidth(" ", size, false); ops.push("BT /" + (w.b ? "F2" : "F1") + " " + size + " Tf " + cx.toFixed(2) + " " + yy.toFixed(2) + " Td " + hex(w.t) + " Tj ET"); cx += pdfWidth(w.t, size, w.b); }); };
  const text = (t, size, { bold = false, indent = 0, after = 6, rgb = [34, 46, 58], before = 0 } = {}) => {
    const lines = wrap(t, size, CW - indent, bold), lh = size * 1.35;
    if (before) { if (y < PH - M) y -= before; }
    need(lh * Math.min(lines.length, 3)); color(rgb);
    lines.forEach(l => { need(lh); y -= lh; drawLine(l, M + indent, y + size * 0.3, size); });
    y -= after;
  };
  if (spec.title) text(spec.title, 22, { bold: true, rgb: [31, 58, 95], after: 4 });
  if (spec.subtitle) text(spec.subtitle, 13, { rgb: [90, 107, 125], after: 12 });
  for (const b of spec.blocks) {
    if (b.type === "heading") text(b.text, [0, 16, 13.5, 12][b.level], { bold: true, rgb: b.level === 2 ? [31, 143, 138] : [31, 58, 95], before: 10, after: 4 });
    else if (b.type === "bullets" || b.type === "numbered") b.items.forEach((it, i) => {
      const size = 11, lines = wrap(it, size, CW - 18), lh = size * 1.35;
      need(lh); color([34, 46, 58]);
      lines.forEach((l, li) => { need(lh); y -= lh; if (li === 0) drawLine([{ t: b.type === "bullets" ? "•" : (i + 1) + ".", b: false }], M + 4, y + size * 0.3, size); drawLine(l, M + 18, y + size * 0.3, size); });
      y -= 3;
    });
    else if (b.type === "table" && b.rows.length) {
      const cols = Math.max(...b.rows.map(r => r.length)), cw = CW / cols, size = 9.5, lh = size * 1.3, pad = 4;
      y -= 4;
      b.rows.forEach((r, ri) => {
        const cells = Array.from({ length: cols }, (_, c) => wrap(r[c] ?? "", size, cw - 2 * pad, ri === 0));
        const h = Math.max(...cells.map(c => c.length)) * lh + 2 * pad;
        need(h);
        if (ri === 0) { ops.push("0.906 0.933 0.961 rg " + M.toFixed(2) + " " + (y - h).toFixed(2) + " " + CW.toFixed(2) + " " + h.toFixed(2) + " re f"); }
        ops.push("0.718 0.765 0.816 RG 0.5 w");
        for (let c = 0; c < cols; c++) ops.push((M + c * cw).toFixed(2) + " " + (y - h).toFixed(2) + " " + cw.toFixed(2) + " " + h.toFixed(2) + " re S");
        color([34, 46, 58]);
        cells.forEach((lines, c) => lines.forEach((l, li) => drawLine(l, M + c * cw + pad, y - pad - (li + 1) * lh + size * 0.3, size)));
        y -= h;
      });
      y -= 10;
    } else if (b.type === "chart") {
      const max = Math.max(...b.values.map(Math.abs), 0) || 1, fmt = v => (Math.round(v * 100) / 100).toLocaleString("en-US") + (b.unit ? " " + b.unit : "");
      const pal = [[31, 143, 138]];
      const lab = (t, size, width) => { let s = String(t); while (s.length > 1 && pdfWidth(s, size, false) > width) s = s.slice(0, -2) + "…"; return s; };
      if (b.title) text(b.title, 11.5, { bold: true, rgb: [31, 58, 95], before: 6, after: 4 });
      if (b.style === "column") {
        const H = 170, base = 18, n = b.values.length, slot = CW / n, bw = Math.min(46, slot * 0.62);
        need(H + base + 26); const y0 = y - H - 12;
        ops.push("0.718 0.765 0.816 RG 0.6 w " + M.toFixed(2) + " " + y0.toFixed(2) + " m " + (M + CW).toFixed(2) + " " + y0.toFixed(2) + " l S");
        b.values.forEach((v, i) => {
          const bh = Math.max(1, Math.abs(v) / max * (H - 14)), x = M + i * slot + (slot - bw) / 2;
          color(pal[0]); ops.push(x.toFixed(2) + " " + y0.toFixed(2) + " " + bw.toFixed(2) + " " + bh.toFixed(2) + " re f");
          color([34, 46, 58]); const vt = lab(fmt(v), 7.5, slot); drawLine([{ t: vt, b: true }], x + bw / 2 - pdfWidth(vt, 7.5, true) / 2, y0 + bh + 3, 7.5);
          const lt = lab(b.labels[i], 7.5, slot - 2); drawLine([{ t: lt, b: false }], M + i * slot + slot / 2 - pdfWidth(lt, 7.5, false) / 2, y0 - 11, 7.5);
        });
        y = y0 - base - 8;
      } else {
        const rh = 17, lw = Math.min(170, CW * 0.32), aw = CW - lw - 70;
        b.values.forEach((v, i) => {
          need(rh); y -= rh;
          color([34, 46, 58]); drawLine([{ t: lab(b.labels[i], 9, lw - 8), b: false }], M, y + 4, 9);
          const bw = Math.max(1, Math.abs(v) / max * aw);
          color(pal[0]); ops.push((M + lw).toFixed(2) + " " + (y + 1).toFixed(2) + " " + bw.toFixed(2) + " 11 re f");
          color([34, 46, 58]); drawLine([{ t: fmt(v), b: true }], M + lw + bw + 5, y + 4, 9);
        });
        y -= 12;
      }
    } else text(b.text, 11, { after: 7 });
  }
  pages.push(ops);
  // Assemble objects: 1 catalog, 2 pages, 3 F1, 4 F2, then page+content pairs.
  const objs = [], kids = [];
  objs[1] = "<< /Type /Catalog /Pages 2 0 R >>";
  objs[3] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
  objs[4] = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>";
  pages.forEach((p, i) => {
    const pid = 5 + i * 2, cid = pid + 1, footer = "BT /F1 8 Tf 0.5 0.5 0.5 rg " + (PW / 2 - 10).toFixed(2) + " 30 Td (" + (i + 1) + " / " + pages.length + ") Tj ET";
    const content = [...p, footer].join("\n");
    kids.push(pid + " 0 R");
    objs[pid] = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + PW + " " + PH + "] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents " + cid + " 0 R >>";
    objs[cid] = "<< /Length " + content.length + " >>\nstream\n" + content + "\nendstream";
  });
  objs[2] = "<< /Type /Pages /Kids [" + kids.join(" ") + "] /Count " + pages.length + " >>";
  let out = "%PDF-1.4\n%âãÏÓ\n"; const offs = [];
  for (let i = 1; i < objs.length; i++) { offs[i] = out.length; out += i + " 0 obj\n" + objs[i] + "\nendobj\n"; }
  const xref = out.length;
  out += "xref\n0 " + objs.length + "\n0000000000 65535 f \n" + offs.slice(1).map(o => String(o).padStart(10, "0") + " 00000 n \n").join("");
  out += "trailer\n<< /Size " + objs.length + " /Root 1 0 R /Info << /Title " + "<FEFF" + Array.from(String(spec.title || "Document")).map(ch => { const c = ch.codePointAt(0); return c > 0xFFFF ? "" : c.toString(16).padStart(4, "0"); }).join("") + "> /Producer (OFFIC8) >> >>\nstartxref\n" + xref + "\n%%EOF";
  const bytes = new Uint8Array(out.length); for (let i = 0; i < out.length; i++) bytes[i] = out.charCodeAt(i) & 0xFF;
  return bytes;
}
function buildDocument(type, spec) {
  const s = docSpecClean(spec);
  // Word has no OFFIC8 chart drawing yet: a chart becomes a titled table there.
  if (type !== "pdf") s.blocks = s.blocks.flatMap(b => b.type !== "chart" ? [b] : [...(b.title ? [{ type: "paragraph", text: "**" + b.title + "**" }] : []), { type: "table", rows: [["Item", b.unit ? "Value (" + b.unit + ")" : "Value"], ...b.labels.map((l, i) => [l, String(b.values[i])])] }]);
  if (!s.blocks.length && !s.sheets.length && !s.slides.length) throw new Error("The model returned an empty document.");
  return type === "xlsx" ? buildXlsx(s) : type === "pptx" ? buildPptx(s) : type === "pdf" ? buildPdf(s) : buildDocx(s);
}
const DOC_SPEC_PROMPT = {
  docx: 'Return JSON: {"title":"...","subtitle":"optional","blocks":[{"type":"heading","level":1,"text":"..."},{"type":"paragraph","text":"..."},{"type":"bullets","items":["..."]},{"type":"numbered","items":["..."]},{"type":"table","rows":[["Header 1","Header 2"],["a","b"]]}]}. Use level 1-3 headings. Use **double asterisks** for bold words inside text.',
  pdf: 'Return JSON: {"title":"...","subtitle":"optional","blocks":[{"type":"heading","level":1,"text":"..."},{"type":"paragraph","text":"..."},{"type":"bullets","items":["..."]},{"type":"numbered","items":["..."]},{"type":"table","rows":[["Header 1","Header 2"],["a","b"]]},{"type":"chart","style":"bar","title":"Chart title","labels":["A","B"],"values":[12,30],"unit":"optional"}]}. Use level 1-3 headings. Use **double asterisks** for bold words inside text. Keep tables to 6 columns or fewer. Charts: when the content has numbers to compare (counts, totals, percentages, statistics, graphs), add chart blocks — "bar" (horizontal, many items or long names) or "column" (up to 14 items, e.g. months) — with real numbers only, values as JSON numbers.',
  xlsx: 'Return JSON: {"title":"...","sheets":[{"name":"Sheet name (max 31 chars)","rows":[["Header A","Header B"],["text",123],["Total","=SUM(B2:B2)"]]}]}. The first row of each sheet is the header. Put numbers as JSON numbers (no currency symbols in number cells; put the currency in the header). Formulas start with = and use Excel A1 references.',
  pptx: 'Return JSON: {"title":"Deck title","subtitle":"optional","slides":[{"title":"Slide title","bullets":["short point","short point"]}]}. A title slide is added automatically from title/subtitle, so do not repeat it. 3-6 short bullets per slide, at most about 15 words each.'
};

// ---------- Documents via Claude (Anthropic Agent Skills through AI Gateway) ----------
const DOC_MIME = { docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", pdf: "application/pdf" };
const ANTHROPIC_HEADERS = { "anthropic-version": "2023-06-01", "anthropic-beta": "code-execution-2025-08-25,skills-2025-10-02,files-api-2025-04-14" };
function collectFileIds(node, out = new Set()) {
  if (Array.isArray(node)) node.forEach(n => collectFileIds(n, out));
  else if (node && typeof node === "object") { if (typeof node.file_id === "string") out.add(node.file_id); for (const v of Object.values(node)) collectFileIds(v, out); }
  return out;
}
async function createDocument(env, agent, rt, args) {
  const route = await aiRoute(env);
  if (route.mode !== "gateway") throw new Error("Document creation needs the Cloudflare AI Gateway route (API Management).");
  if (!rt.document.length) throw new Error("No document model is assigned to " + agentName(agent) + ". Assign a document model (Claude or Gemini) in the Document column of API Management.");
  const type = DOC_MIME[args.type] ? args.type : "docx";
  const instructions = String(args.instructions || "").trim().slice(0, 15000);
  if (!instructions) throw new Error("Document instructions are required.");
  const base = String(args.filename || "document").replace(/\.[a-z0-9]+$/i, "").replace(/[^\w\- ]+/g, "").trim().slice(0, 60) || "document";
  const r = await withFallback(rt.document, async alias => {
    const m = await gwModel(env, alias);
    if (m.provider !== "anthropic") {
      // Gemini, Groq, OpenAI: the model writes the content as JSON and OFFIC8 builds the file.
      const data = await modelChat(env, alias, { messages: [
        { role: "system", content: "You write the content of business documents for OFFIC8. Reply with ONE JSON object only, no markdown fences, no commentary. " + DOC_SPEC_PROMPT[type] + " Write complete, finished content (no lorem ipsum). Mark unknown facts as [confirm ...]." },
        { role: "user", content: "File type: ." + type + "\nFile name: " + base + "." + type + "\n\nInstructions:\n" + instructions }
      ], temperature: 0.4, max_tokens: 12000, response_format: { type: "json_object" } }, { agent });
      const text = data?.choices?.[0]?.message?.content || "";
      if (!text) throw new Error("The document model returned no content.");
      const bytes = buildDocument(type, parseJsonLoose(text));
      return { files: [{ bytes, name: base + "." + type, type: DOC_MIME[type] }], text: "" };
    }
    const body = { model: m.model, max_tokens: 16000, container: { skills: [{ type: "anthropic", skill_id: type, version: "latest" }] }, tools: [{ type: "code_execution_20250825", name: "code_execution" }], messages: [{ role: "user", content: "Create a ." + type + " file named \"" + base + "." + type + "\" using the " + type + " skill. Write the finished file to the outputs directory. Reply with one short sentence when done.\n\nCONTENT AND LAYOUT:\n" + instructions }] };
    let data;
    for (let turn = 0; turn < 5; turn++) {
      data = await gwFetch(env, route, "anthropic/v1/messages", { body, agent, timeout: 280000, headers: ANTHROPIC_HEADERS, retries: 1 });
      if (data?.stop_reason !== "pause_turn") break;
      body.messages = [...body.messages, { role: "assistant", content: data.content }];
      if (data.container?.id) body.container = { ...body.container, id: data.container.id };
    }
    const ids = [...collectFileIds(data?.content || [])];
    if (!ids.length) throw new Error("Claude finished but returned no file. " + String((data?.content || []).filter(c => c.type === "text").map(c => c.text).join(" ")).slice(0, 300));
    const files = [];
    for (const id of ids.slice(0, 4)) {
      const meta = await gwFetch(env, route, "anthropic/v1/files/" + encodeURIComponent(id), { method: "GET", agent, headers: ANTHROPIC_HEADERS, retries: 1 }).catch(() => ({}));
      const res = await gwFetch(env, route, "anthropic/v1/files/" + encodeURIComponent(id) + "/content", { method: "GET", agent, raw: true, timeout: 60000, headers: ANTHROPIC_HEADERS, retries: 2 });
      const bytes = new Uint8Array(await res.arrayBuffer());
      const name = String(meta?.filename || (base + "." + type)).split("/").pop();
      const ext = (name.split(".").pop() || type).toLowerCase();
      files.push({ bytes, name, type: DOC_MIME[ext] || meta?.mime_type || res.headers.get("content-type") || "application/octet-stream" });
    }
    return { files, text: (data?.content || []).filter(c => c.type === "text").map(c => c.text).join(" ").slice(0, 400) };
  });
  const attachments = [];
  for (const f of r.value.files) { const saved = await saveAgentFile(env, agent, f.bytes, f.name, f.type); attachments.push({ kind: "file", ...saved, caption: f.name }); }
  return { attachments, note: r.value.text, model: r.model };
}

// ---------- Learning Center ----------
function phParts(date = new Date()) {
  const p = Object.fromEntries(new Intl.DateTimeFormat("en-CA", { timeZone: PH_TZ, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(date).map(x => [x.type, x.value]));
  return { date: p.year + "-" + p.month + "-" + p.day, hour: Number(p.hour), minute: Number(p.minute) };
}
function prevDate(d) { const [y, m, dd] = d.split("-").map(Number); return new Date(Date.UTC(y, m - 1, dd - 1)).toISOString().slice(0, 10); }
// The night of 2026-12-05 runs from 00:00 to 05:00 on 2026-12-05 (Philippine time).
function nightDate(date = new Date()) { return phParts(date).date; }
const LEARNING_DEFAULTS = { enabled: true, cyclesPerRun: 1, brandGuide: "", focus: {}, telegramReport: true, curriculumPerNight: 6 };
async function learningSettings(env, fresh = false) { return { ...LEARNING_DEFAULTS, ...(await getSetting(env, "learning-settings", {}, fresh) || {}) }; }
// Models sometimes return almost-JSON (quotes inside text, trailing commas, smart quotes, raw newlines).
// A string's raw characters as a JSON string literal (keeps valid escapes, escapes the rest).
function jsonLiteral(raw) {
  let o = '"';
  for (let i = 0; i < raw.length; i++) {
    const c = raw[i];
    if (c === "\\") { const n = raw[i + 1]; if (n !== undefined && 'nrtbf"\\/u'.includes(n)) { o += c + n; i++; } else o += "\\\\"; continue; }
    if (c === '"') o += '\\"'; else if (c === "\n") o += "\\n"; else if (c === "\r" || c === "\t") o += " "; else o += c;
  }
  return o + '"';
}
function repairJson(src) {
  let out = "", inStr = false;
  for (let i = 0; i < src.length; i++) {
    const c = src[i];
    if (!inStr) {
      if (c === '"') { inStr = true; out += c; continue; }
      if (c === "'") {
        // Some models write Python-style values: 'text'. Read to the quote that ends the value (followed by , : } or ]).
        let j = i + 1, raw = "";
        for (; j < src.length; j++) {
          const d = src[j];
          if (d === "\\" && j + 1 < src.length) { if (src[j + 1] === "'") { raw += "'"; j++; continue; } raw += d + src[j + 1]; j++; continue; }
          if (d === "'") { let k = j + 1; while (k < src.length && /\s/.test(src[k])) k++; if (k >= src.length || ",:}]".includes(src[k])) break; }
          raw += d;
        }
        out += jsonLiteral(raw); i = j; continue;
      }
      const lit = (c === "T" || c === "F" || c === "N") && src.slice(i).match(/^(True|False|None)\b/);
      if (lit) { out += lit[1] === "True" ? "true" : lit[1] === "False" ? "false" : "null"; i += lit[1].length - 1; continue; }
      out += c; continue;
    }
    if (c === "\\") { out += c + (src[i + 1] ?? ""); i++; continue; }
    if (c === "\n") { out += "\\n"; continue; }
    if (c === "\r" || c === "\t") { out += " "; continue; }
    if (c === '"') {
      let j = i + 1; while (j < src.length && /\s/.test(src[j])) j++;
      if (j >= src.length || ",:}]".includes(src[j])) { inStr = false; out += c; } else out += '\\"';
      continue;
    }
    out += c;
  }
  return out.replace(/,\s*([}\]])/g, "$1");
}
function parseJsonLoose(text) {
  const s = String(text || "").replace(/```(?:json)?/gi, "").replace(/[\u201C\u201D]/g, '"').replace(/[\u2018\u2019]/g, "'");
  const a = s.indexOf("{"), b = s.lastIndexOf("}");
  if (a < 0 || b <= a) throw new Error("The model did not return JSON.");
  const body = s.slice(a, b + 1);
  try { return JSON.parse(body); } catch (first) {
    try { return JSON.parse(repairJson(body)); } catch { throw first; }
  }
}
async function agentJson(env, agent, system, user, maxTokens = 3000) {
  return withActivity(env, agent, "thinking", () => agentJsonRun(env, agent, system, user, maxTokens));
}
async function agentJsonRun(env, agent, system, user, maxTokens = 3000) {
  const rt = await agentRuntime(env, agent);
  if (!rt.chat.length) throw new Error(agentName(agent) + " has no chat model assigned.");
  const ask = async (messages, jsonMode) => {
    const once = (alias, msgs) => modelChat(env, alias, { messages: msgs, temperature: 0.2, max_tokens: maxTokens, stream: false, ...(jsonMode ? { response_format: { type: "json_object" } } : {}) }, { agent });
    const r = await withFallback(rt.chat, async alias => { try { return await once(alias, messages); } catch (error) { if (!/tool choice is none|called a tool|tool_use_failed/i.test(String(error.message))) throw error; return once(alias, [{ ...messages[0], content: messages[0].content + "\nIMPORTANT: no tools exist in this step." }, ...messages.slice(1)]); } });
    return { text: String(r.value?.choices?.[0]?.message?.content || ""), model: r.model };
  };
  const messages = [{ role: "system", content: system + "\nAlways answer with one valid JSON object: every key and every text value wrapped in double quotes, like {\"title\": \"The 'best' beans\"}. If a text value needs quotation marks inside it, use single quotes there (as in 'best'), never around the value itself." }, { role: "user", content: user }];
  let r;
  try { r = await ask(messages, true); } catch { r = await ask(messages, false); } // some models reject JSON mode
  try { return { json: parseJsonLoose(r.text), model: r.model }; }
  catch (error) {
    // One correction round: show the model its own output and the parse error.
    const fix = await ask([...messages, { role: "assistant", content: r.text.slice(0, 6000) }, { role: "user", content: "That was not valid JSON (" + String(error.message).slice(0, 160) + "). Send the same content again as ONE valid JSON object only, with no double quotes inside text values." }], false);
    return { json: parseJsonLoose(fix.text), model: fix.model };
  }
}
function judgesFor(agent) {
  if (agent === "analyst") return ["inspector", "secretary"];
  if (agent === "inspector") return ["analyst", "secretary"];
  return ["analyst", "inspector"];
}
async function logLearning(env, runDate, agent, topic, outcome, detail) {
  await env.DB.prepare("INSERT INTO offic8_learning_log (id,run_date,agent_id,topic,outcome,detail,created_at) VALUES (?,?,?,?,?,?,?)").bind(crypto.randomUUID(), runDate, agent, topic, outcome, String(detail || "").slice(0, 1000), new Date().toISOString()).run();
}
async function learningCycle(env, opts = {}) {
  await ensureLearningTables(env);
  const settings = await learningSettings(env, true);
  const roster = [...AGENTS];
  let agent = opts.agent && AGENTS.has(opts.agent) ? opts.agent : null;
  if (!agent) {
    const state = await getSetting(env, "learning-state", {}, true) || {};
    const idx = Number(state.next || 0) % roster.length;
    agent = roster[idx];
    await putSetting(env, "learning-state", { ...state, next: idx + 1 });
  }
  const runDate = opts.runDate || nightDate();
  const bio = await agentBio(env, agent);
  const extraFocus = String(settings.focus?.[agent] || "").split(/\n|;/).map(x => x.trim()).filter(Boolean);
  const focusList = [...extraFocus, ...bio.learningFocus];
  const stats = await env.DB.prepare("SELECT SUM(status='accepted') AS accepted, COUNT(*) AS total FROM offic8_knowledge WHERE agent_id=?").bind(agent).first();
  const level = levelFor(Number(stats?.accepted || 0));
  const topic = opts.topic || focusList[Number(stats?.total || 0) % focusList.length];
  const recent = ((await env.DB.prepare("SELECT title FROM offic8_knowledge WHERE agent_id=? ORDER BY created_at DESC LIMIT 15").bind(agent).all()).results || []).map(r => r.title);
  const levelWord = { LOW: "beginner guide basics", MEDIUM: "best practices practical examples", HIGH: "advanced techniques expert case study" }[level];
  try {
    const search = await webSearch(env, topic + " " + levelWord, 5);
    if (!search.results.length) { await logLearning(env, runDate, agent, topic, "skipped", "Search returned no results."); return { ok: false, agent, topic, outcome: "skipped" }; }
    const sourcesText = search.results.map((r, i) => "[" + (i + 1) + "] " + r.title + " — " + r.url + "\n" + r.content).join("\n\n");
    const lesson = await agentJson(env, agent,
      "You are " + agentName(agent) + " of OFFIC8 studying to get better at your job. Your profile:\n" + bio.text.slice(0, 2500),
      "NIGHT STUDY — level " + level + " (" + { LOW: "foundations", MEDIUM: "intermediate practice", HIGH: "advanced mastery" }[level] + ").\nTopic: " + topic + "\n" +
      (recent.length ? "Lessons you already have (do not repeat them): " + recent.join("; ") + "\n" : "") +
      "Using ONLY the search results below, write one practical lesson that will help you do your job better. Do not add facts that are not in the sources.\n\nSEARCH RESULTS:\n" + sourcesText +
      "\n\nReply with JSON only: {\"title\": \"short lesson title\", \"summary\": \"2-3 sentence summary\", \"key_points\": [\"3-7 concrete points\"], \"how_to_apply\": \"how you will use this in your OFFIC8 work\", \"sources\": [source numbers you used]}");
    const L = lesson.json;
    const title = String(L.title || "").trim().slice(0, 160);
    if (!title) throw new Error("The lesson had no title.");
    const used = (Array.isArray(L.sources) ? L.sources : []).map(n => search.results[Number(n) - 1]).filter(Boolean);
    const sources = (used.length ? used : search.results).map(r => ({ title: r.title, url: r.url }));
    const content = "KEY POINTS:\n" + (Array.isArray(L.key_points) ? L.key_points : []).map(p => "- " + String(p)).join("\n") + "\n\nHOW TO APPLY:\n" + String(L.how_to_apply || "");
    const reviews = [];
    for (const judge of judgesFor(agent)) {
      if (!AGENTS.has(judge)) continue;
      const roleNote = judge === "analyst" ? "Judge ACCURACY and USEFULNESS: is every point supported by the sources, correct, and useful for this agent's job?" : judge === "inspector" ? "Judge QUALITY, SAFETY and FIT: is it clear, safe, legal, on-brand and appropriate for this agent's role?" : "Judge as a second reviewer: is it accurate, useful and appropriate for this agent's role?";
      try {
        const v = await agentJson(env, judge, "You are " + agentName(judge) + " of OFFIC8, reviewing what another agent learned overnight. Be strict: reject anything unsupported, wrong, unsafe, trivial, or outside the agent's role.",
          roleNote + "\n\nLEARNER: " + agentName(agent) + " — " + agentRole(agent) + "\nLESSON TITLE: " + title + "\nSUMMARY: " + String(L.summary || "") + "\n" + content + "\n\nSOURCES:\n" + sourcesText.slice(0, 6000) +
          "\n\nReply with JSON only: {\"verdict\": \"accept\" or \"reject\", \"score\": 1-10, \"note\": \"one or two sentences explaining why\"}", 1500);
        reviews.push({ judge, verdict: /accept/i.test(String(v.json.verdict)) ? "accept" : "reject", score: Math.max(0, Math.min(10, Number(v.json.score) || 0)), note: String(v.json.note || "").slice(0, 400) });
      } catch (error) { reviews.push({ judge, verdict: "unavailable", score: null, note: String(error.message || error).slice(0, 200) }); }
    }
    const status = reviews.some(r => r.verdict === "unavailable") ? "pending" : reviews.every(r => r.verdict === "accept" && r.score >= 6) ? "accepted" : "rejected";
    const now = new Date().toISOString();
    await env.DB.prepare("INSERT INTO offic8_knowledge (id,agent_id,topic,level,title,summary,content,sources,status,reviews,run_date,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)")
      .bind(crypto.randomUUID(), agent, topic, level, title, String(L.summary || "").slice(0, 800), content.slice(0, 4000), JSON.stringify(sources), status, JSON.stringify(reviews), runDate, now, now).run();
    await logLearning(env, runDate, agent, topic, status, title);
    return { ok: true, agent, topic, level, title, status, reviews };
  } catch (error) {
    await logLearning(env, runDate, agent, topic, "error", error.message || error);
    return { ok: false, agent, topic, outcome: "error", error: String(error.message || error) };
  }
}
async function morningReport(env, runDate, { force = false } = {}) {
  await ensureLearningTables(env);
  const existing = await env.DB.prepare("SELECT * FROM offic8_reports WHERE run_date=?").bind(runDate).first();
  if (existing && !force) return existing;
  const rows = (await env.DB.prepare("SELECT agent_id,title,summary,status,reviews,level FROM offic8_knowledge WHERE run_date=? ORDER BY agent_id, created_at").bind(runDate).all()).results || [];
  const errors = (await env.DB.prepare("SELECT agent_id,topic,detail FROM offic8_learning_log WHERE run_date=? AND outcome IN ('error','skipped') ORDER BY created_at").bind(runDate).all()).results || [];
  const training = (await env.DB.prepare("SELECT agent_id,topic,outcome,detail FROM offic8_learning_log WHERE run_date=? AND topic LIKE 'Curriculum%' AND outcome IN ('done','passed','failed') ORDER BY created_at").bind(runDate).all()).results || [];
  if (!rows.length && !errors.length && !training.length) return null;
  const stats = { accepted: rows.filter(r => r.status === "accepted").length, rejected: rows.filter(r => r.status === "rejected").length, pending: rows.filter(r => r.status === "pending").length, errors: errors.length };
  const evidence = rows.map(r => { let rv = []; try { rv = JSON.parse(r.reviews || "[]"); } catch {} return "- [" + r.status.toUpperCase() + "] " + agentName(r.agent_id) + " (" + r.level + "): " + r.title + " — " + String(r.summary || "").slice(0, 300) + (r.status !== "accepted" ? " | Reviews: " + rv.map(x => agentName(x.judge) + " " + x.verdict + (x.score != null ? " " + x.score + "/10" : "") + ": " + x.note).join("; ") : ""); }).join("\n").slice(0, 9000);
  const trainText = training.map(t => "- " + agentName(t.agent_id) + ": " + t.topic.replace("Curriculum ", "") + " → " + t.outcome + (t.detail ? " (" + String(t.detail).slice(0, 140) + ")" : "")).join("\n").slice(0, 2000);
  const errText = errors.map(e => "- " + agentName(e.agent_id) + " (" + e.topic + "): " + String(e.detail || "").slice(0, 160)).join("\n").slice(0, 2000);
  let text;
  try {
    const rt = await agentRuntime(env, "secretary");
    if (!rt.chat.length) throw new Error("no model");
    const r = await withFallback(rt.chat, alias => modelChat(env, alias, { messages: [
      { role: "system", content: "You are the Secretary of OFFIC8 writing the morning report for the Chief (the user). Use ONLY the evidence given. Do not invent anything. Be warm, short and useful. Plain text with simple headings and bullets; no tables." },
      { role: "user", content: "Night study of " + runDate + " (12–5 AM Philippine time). Totals: " + stats.accepted + " approved, " + stats.rejected + " rejected, " + stats.pending + " waiting for review, " + stats.errors + " problems.\n\nLESSONS:\n" + (evidence || "none") + "\n\nPROBLEMS:\n" + (errText || "none") +
        (trainText ? "\n\nCURRICULUM TRAINING TONIGHT:\n" + trainText : "") + "\n\nWrite: 1) Good-morning greeting and one-line summary, 2) What each agent learned (approved only) and who passed curriculum steps, 3) What was rejected or failed and why (one line each), 4) Problems that need the Chief's attention, 5) One suggestion for today." }
    ], temperature: 0.4, max_tokens: 1500, stream: false }, { agent: "secretary" }));
    text = String(r.value?.choices?.[0]?.message?.content || "").trim();
  } catch {}
  if (!text) text = "Good morning, Chief! Night study summary for " + runDate + ":\n\nApproved: " + stats.accepted + " · Rejected: " + stats.rejected + " · Waiting: " + stats.pending + " · Problems: " + stats.errors + (evidence ? "\n\nLessons:\n" + evidence : "") + (errText ? "\n\nProblems:\n" + errText : "");
  const now = new Date().toISOString();
  await env.DB.prepare("INSERT INTO offic8_reports (run_date,text,stats,telegram_sent,created_at) VALUES (?,?,?,0,?) ON CONFLICT(run_date) DO UPDATE SET text=excluded.text, stats=excluded.stats, created_at=excluded.created_at").bind(runDate, text, JSON.stringify(stats), now).run();
  return await env.DB.prepare("SELECT * FROM offic8_reports WHERE run_date=?").bind(runDate).first();
}
async function deliverReportToTelegram(env, report) {
  if (!report || report.telegram_sent) return false;
  const s = await learningSettings(env);
  if (!s.telegramReport) return false;
  const ok = await telegramSend(env, "☀️ OFFIC8 morning report (" + report.run_date + ")\n\n" + report.text).catch(() => false);
  if (ok) await env.DB.prepare("UPDATE offic8_reports SET telegram_sent=1 WHERE run_date=?").bind(report.run_date).run();
  return ok;
}
// ---------- Workbook reports (report-engine.js: the same engine runs in the browser) ----------
const REPORT_LIMITS = { maxRows: 50000, maxCols: 80 };
const WORKBOOK_RE = /\.(xlsx|xlsm|csv|tsv)$/i;
// Finds a stored work file by its /api/work-files/... link, id or name (the agent's own files first, then everyone's).
async function findWorkFile(env, agent, ref) {
  const s = String(ref || "").trim();
  if (!s) return null;
  const get = async (a, id) => { const obj = await env.BUCKET.get("work-files/" + a + "/" + id); return obj ? { agent: a, id, obj, name: obj.customMetadata?.fileName || id } : null; };
  const m = s.match(/\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})/i);
  if (m && AGENTS.has(m[1])) return get(m[1], m[2]);
  if (/^[0-9a-f-]{36}$/i.test(s)) { for (const a of [agent, ...[...AGENTS].filter(x => x !== agent)]) { const f = await get(a, s); if (f) return f; } return null; }
  const want = s.toLowerCase().replace(/^.*[\\/]/, "");
  for (const prefix of ["work-files/" + agent + "/", "work-files/"]) {
    const listed = await env.BUCKET.list({ prefix, limit: 1000, include: ["customMetadata"] });
    const objs = listed.objects.filter(o => o.customMetadata?.fileName).sort((a, b) => new Date(b.uploaded) - new Date(a.uploaded));
    const hit = objs.find(o => o.customMetadata.fileName.toLowerCase() === want) || objs.find(o => o.customMetadata.fileName.toLowerCase().includes(want));
    if (hit) { const [, a, id] = hit.key.split("/"); return get(a, id); }
  }
  return null;
}
async function reportInsights(env, agent, facts, focus = "") {
  const rt = await agentRuntime(env, AGENTS.has(agent) ? agent : "analyst");
  if (!rt.chat.length) throw new Error("No chat model is assigned to " + agentName(rt.agent) + ".");
  const r = await withFallback(rt.chat, async alias => {
    const d = await modelChat(env, alias, { messages: [
      { role: "system", content: "You are the " + agentName(rt.agent) + " of OFFIC8 writing the insights section of a data report for the owner. Use ONLY the computed facts given; they are exact. Quote numbers as given, never invent numbers, causes or comparisons that are not in the facts, and say nothing about data you were not given. Short plain sentences, no markdown. Return JSON only: {\"insights\": [3 to 6 sentences], \"recommendations\": [0 to 3 practical next steps, each starting with a verb]}." },
      { role: "user", content: (focus ? "The owner wants to know: " + String(focus).slice(0, 500) + "\n\n" : "") + "FACTS (JSON):\n" + JSON.stringify(facts).slice(0, 24000) }
    ], temperature: 0.3, max_tokens: 1500, response_format: { type: "json_object" } }, { agent: rt.agent });
    const v = parseJsonLoose(d?.choices?.[0]?.message?.content || "");
    if (!Array.isArray(v.insights) || !v.insights.length) throw new Error("The model returned no insights.");
    return v;
  });
  // Keep only sentences whose numbers can be found in the facts (rounding allowed): no invented figures in a report.
  const known = [...JSON.stringify(facts).matchAll(/-?\d[\d,]*(?:\.\d+)?/g)].map(m => Number(m[0].replace(/,/g, ""))).filter(Number.isFinite);
  const checked = x => [...String(x).matchAll(/-?\d[\d,]*(?:\.\d+)?/g)].map(m => Number(m[0].replace(/,/g, ""))).every(n => Math.abs(n) <= 12 || known.some(f => Math.abs(Math.abs(f) - Math.abs(n)) <= Math.max(0.051, Math.abs(n) * 0.005)));
  const insights = r.value.insights.map(x => String(x).slice(0, 400)).filter(checked);
  if (!insights.length) throw new Error("The insights did not match the calculated numbers.");
  return { dropped: r.value.insights.length - insights.length, insights: insights.slice(0, 8), recommendations: (Array.isArray(r.value.recommendations) ? r.value.recommendations : []).slice(0, 4).map(x => String(x).slice(0, 300)), by: agentName(rt.agent), model: r.model };
}
function pickSheet(wb, wanted) {
  const w = String(wanted || "").trim().toLowerCase();
  if (w) { const s = wb.sheets.find(x => x.name.toLowerCase() === w) || wb.sheets.find(x => x.name.toLowerCase().includes(w)); if (s) return s; }
  return [...wb.sheets].sort((a, b) => (a.hidden - b.hidden) || (b.rows.length - a.rows.length))[0];
}
// Builds a PDF report from a stored workbook and saves it to the agent's files.
async function makeWorkbookReport(env, agent, args = {}) {
  const f = await findWorkFile(env, agent, args.file);
  if (!f) return { ok: false, error: "Workbook not found. Give its /api/work-files/... link or exact file name (the owner can upload it in the agent's Files tab)." };
  let wb;
  try { wb = await readWorkbook(new Uint8Array(await f.obj.arrayBuffer()), f.name, REPORT_LIMITS); } catch (error) { return { ok: false, error: f.name + ": " + error.message }; }
  const sheet = pickSheet(wb, args.sheet);
  if (!sheet || !sheet.rows.length) return { ok: false, error: "The sheet has no data rows." };
  const d = suggestOptions(sheet);
  const has = v => v !== undefined && v !== null && String(v).trim() !== "";
  const opts = {
    ...d, source: f.name,
    title: has(args.title) ? String(args.title).slice(0, 120) : d.title,
    groupBy: has(args.group_by) ? String(args.group_by) : d.groupBy,
    measure: args.measure === "none" ? "" : has(args.measure) ? String(args.measure) : d.measure,
    measureAgg: args.measure_function === "average" ? "average" : args.measure_function === "sum" ? "sum" : d.measureAgg,
    dateColumn: has(args.date_column) ? String(args.date_column) : d.dateColumn,
    dateFrom: has(args.date_from) ? String(args.date_from) : "", dateTo: has(args.date_to) ? String(args.date_to) : "",
    filter: has(args.filter_column) && Array.isArray(args.filter_values) && args.filter_values.length ? { column: String(args.filter_column), values: args.filter_values.map(String).slice(0, 50) } : null,
    columns: Array.isArray(args.columns) && args.columns.length ? args.columns.map(String).slice(0, 14) : d.columns,
    maxRows: Number.isFinite(Number(args.max_rows)) ? Math.max(0, Math.min(2000, Number(args.max_rows))) : 100,
    sortBy: has(args.sort_by) ? String(args.sort_by) : "", sortDir: args.sort_dir === "asc" || args.sort_dir === "desc" ? args.sort_dir : ""
  };
  let { spec, facts } = buildReport(sheet, opts);
  let aiNote = "", aiInsights = [];
  if (args.insights !== false) {
    try { const ai = await reportInsights(env, agent, facts, args.focus); spec = withInsights(spec, ai.insights, ai.recommendations, ai.by); aiInsights = ai.insights; }
    catch (error) { aiNote = "AI insights were skipped (" + String(error.message || error).slice(0, 120) + "); the report has the calculated facts only."; }
  }
  const pdf = await renderReportPdf(spec);
  const name = String(spec.title || "Report").replace(/[\\/:*?"<>|\r\n]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) + ".pdf";
  const saved = await saveAgentFile(env, f.agent && args.save_to_source ? f.agent : agent, pdf, name, "application/pdf");
  return { ok: true, attachment: { kind: "file", ...saved, caption: name }, reply_rule: "Tell the owner the findings using ONLY the facts in summary and insights below. Do not mention any name, value or number that is not listed here.", insights: aiInsights, sheet: sheet.name, sheets: wb.sheets.map(x => x.name), rows: facts.rows, summary: facts.summary, used: { group_by: opts.groupBy, measure: opts.measure, measure_function: opts.measureAgg, date_column: opts.dateColumn, filter: opts.filter, table_rows: opts.maxRows }, columns: facts.columns.map(c => c.name + " (" + c.type + ")"), note: aiNote };
}
function reportTool() {
  return { type: "function", function: { name: "make_workbook_report", description: "Turn an Excel workbook (.xlsx) or CSV file into a finished PDF report: headline numbers, a summary, a bar chart and table per category, a monthly chart, a column overview and the data table, plus your insights. All numbers are calculated exactly by OFFIC8. Use it whenever the owner asks for a report, summary, breakdown or analysis of a spreadsheet. Options you leave out are chosen automatically.", parameters: { type: "object", properties: {
    file: { type: "string", description: "The workbook: its /api/work-files/... link, or its file name." },
    title: { type: "string" }, sheet: { type: "string", description: "Sheet name (default: the largest sheet)." },
    group_by: { type: "string", description: "Column to break the data down by (e.g. Barangay, Status, Product)." },
    measure: { type: "string", description: "Number column to total or average (e.g. Amount). Use \"none\" to count records only." },
    measure_function: { type: "string", enum: ["sum", "average"] },
    date_column: { type: "string" }, date_from: { type: "string", description: "YYYY-MM-DD" }, date_to: { type: "string", description: "YYYY-MM-DD" },
    filter_column: { type: "string" }, filter_values: { type: "array", items: { type: "string" }, description: "Keep only rows whose filter_column is one of these values." },
    columns: { type: "array", items: { type: "string" }, description: "Columns for the data table." },
    max_rows: { type: "number", description: "Rows in the data table (0 = no data table, default 100)." },
    sort_by: { type: "string" }, sort_dir: { type: "string", enum: ["asc", "desc"] },
    focus: { type: "string", description: "What the owner wants to learn; guides the insights." }
  }, required: ["file"] } } };
}
// ---------- Zip uploads: unpacked into separate files so agents can read each one ----------
const ZIP_RE = /\.zip$/i, ZIP_MAX_FILES = 30, ZIP_MAX_FILE = 25 * 1024 * 1024, ZIP_MAX_TOTAL = 80 * 1024 * 1024;
const MIME_BY_EXT = { xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12", csv: "text/csv", tsv: "text/tab-separated-values",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", pdf: "application/pdf",
  png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", webp: "image/webp", gif: "image/gif", txt: "text/plain", md: "text/markdown", json: "application/json", mp3: "audio/mpeg", wav: "audio/wav", m4a: "audio/mp4", mp4: "video/mp4" };
// Every file inside a zip as bytes (folders, Mac "__MACOSX" copies and hidden files skipped).
async function unzipFiles(bytes) {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), dec = new TextDecoder(), out = [];
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error("This is not a valid .zip file.");
  let p = dv.getUint32(eocd + 16, true), total = 0;
  const count = dv.getUint16(eocd + 10, true);
  for (let n = 0; n < count && dv.getUint32(p, true) === 0x02014b50; n++) {
    const flags = dv.getUint16(p + 8, true), method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true), nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const path = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
    p += 46 + nlen + xlen + clen;
    const base = path.split("/").pop();
    if (!base || path.endsWith("/") || /(^|\/)__MACOSX\//.test(path) || base.startsWith(".") || base.startsWith("~$")) continue;
    if (flags & 1) throw new Error("The zip is password-protected; send the files themselves.");
    if (method !== 0 && method !== 8) continue;
    if (usize > ZIP_MAX_FILE || (total += usize) > ZIP_MAX_TOTAL || out.length >= ZIP_MAX_FILES) { out.skipped = (out.skipped || 0) + 1; continue; }
    const start = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), data = bytes.subarray(start, start + csize);
    out.push({ name: base.slice(0, 150), data: method === 8 ? await inflateRaw(data) : data.slice() });
  }
  return out;
}
// Replaces each zip among the given work-file ids with the files inside it (saved next to it in the same agent's files).
async function expandZipIds(env, agent, ids, note = []) {
  const out = [];
  for (const id of ids) {
    const obj = await env.BUCKET.get("work-files/" + agent + "/" + id);
    const name = obj?.customMetadata?.fileName || "", type = obj?.httpMetadata?.contentType || "";
    if (!obj || !(ZIP_RE.test(name) || /zip/.test(type))) { out.push(id); continue; }
    try {
      const files = await unzipFiles(new Uint8Array(await obj.arrayBuffer()));
      for (const f of files) { const ext = (f.name.split(".").pop() || "").toLowerCase(); out.push((await saveAgentFile(env, agent, f.data, f.name, MIME_BY_EXT[ext] || "application/octet-stream")).id); }
      note.push(name + ": unpacked " + files.length + " file" + (files.length === 1 ? "" : "s") + (files.skipped ? " (" + files.skipped + " skipped: too many or too large)" : "") + " — " + files.map(f => f.name).join(", "));
    } catch (error) { note.push(name + ": could not unpack (" + String(error.message || error).slice(0, 120) + ")"); out.push(id); }
  }
  return out;
}

// ---------- Consolidate several workbooks (or sheets) into one ----------
// Rows from every sheet go under one header row; columns are matched by their header name (ignoring case,
// spaces and punctuation), new columns are added at the end, and "Source file" / "Source sheet" say where each
// row came from. A "Sources" sheet lists what was merged. Exact copy of the values: nothing is retyped by AI.
const colKey = s => String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, "");
function cellOut(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) return isNaN(v) ? "" : v.toISOString().slice(0, 10);
  return v;
}
async function consolidateWorkbooks(env, agent, args = {}) {
  const refs = (Array.isArray(args.files) ? args.files : [args.files]).map(String).filter(Boolean).slice(0, 25);
  if (!refs.length) return { ok: false, error: "List the workbooks to merge (their /api/work-files/... links or file names)." };
  const mode = args.sheets === "largest" ? "largest" : "all", withSource = args.add_source_columns !== false;
  const header = [], keyIdx = new Map(), rows = [], sources = [], problems = [];
  for (const ref of refs) {
    const f = await findWorkFile(env, agent, ref);
    if (!f) { problems.push(ref + ": not found"); continue; }
    if (!WORKBOOK_RE.test(f.name)) { problems.push(f.name + ": not a workbook (.xlsx or .csv)"); continue; }
    let wb;
    try { wb = await readWorkbook(new Uint8Array(await f.obj.arrayBuffer()), f.name, REPORT_LIMITS); } catch (error) { problems.push(f.name + ": " + error.message); continue; }
    const sheets = (mode === "largest" ? [pickSheet(wb)] : wb.sheets.filter(s => !s.hidden)).filter(s => s && s.rows.length);
    if (!sheets.length) { problems.push(f.name + ": no data rows"); continue; }
    for (const s of sheets) {
      const map = s.header.map(h => {
        const k = colKey(h) || colKey("column" + h);
        if (!keyIdx.has(k)) { keyIdx.set(k, header.length); header.push(String(h)); }
        return keyIdx.get(k);
      });
      for (const r of s.rows) {
        const row = [];
        r.forEach((v, j) => { row[map[j]] = cellOut(v); });
        rows.push({ file: f.name, sheet: s.name, row });
      }
      sources.push([f.name, s.name, s.rows.length, s.header.length, (s.notes || []).join(" ").slice(0, 200)]);
    }
  }
  if (!rows.length) return { ok: false, error: "Nothing to merge. " + problems.join("; ") };
  const head = [...(withSource ? ["Source file", "Source sheet"] : []), ...header];
  const table = [head, ...rows.map(x => [...(withSource ? [x.file, x.sheet] : []), ...header.map((_, i) => x.row[i] ?? "")])];
  const title = String(args.file_name || "Consolidated").replace(/\.xlsx$/i, "").replace(/[\\/:*?"<>|\r\n]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) || "Consolidated";
  const spec = { title, blocks: [], sheets: [{ name: "Consolidated", rows: table }, { name: "Sources", rows: [["File", "Sheet", "Rows", "Columns", "Notes"], ...sources, ...problems.map(p => ["(skipped)", p, "", "", ""])] }] };
  const bytes = buildXlsx(spec);
  const saved = await saveAgentFile(env, agent, bytes, title + ".xlsx", DOC_MIME.xlsx);
  return { ok: true, attachment: { kind: "file", ...saved, caption: title + ".xlsx" }, rows: rows.length, columns: head.length, sheets_merged: sources.length,
    from: sources.map(s => s[0] + " › " + s[1] + " (" + s[2] + " rows)"), skipped: problems,
    reply_rule: "Tell the owner the file is ready (it is attached to your reply and saved in your Files), how many rows and columns it has and which files and sheets went in. Mention anything skipped." };
}
function consolidateTool() {
  return { type: "function", function: { name: "consolidate_workbooks", description: "Merge several Excel/CSV workbooks (or all sheets of one workbook) into ONE .xlsx: every row from every sheet under one header row, columns matched by name, with Source file / Source sheet columns and a Sources sheet. Exact values, no retyping. Use this whenever the owner asks to consolidate, combine or merge spreadsheets or sheets into one. The finished file is saved to your Files and attached to your reply.", parameters: { type: "object", properties: {
    files: { type: "array", items: { type: "string" }, description: "The workbooks: their /api/work-files/... links (or file names), in the order to stack them." },
    file_name: { type: "string", description: "Name for the new workbook (without .xlsx), e.g. the name the owner asked for." },
    sheets: { type: "string", enum: ["all", "largest"], description: "Merge all visible sheets of each workbook (default) or only its largest sheet." },
    add_source_columns: { type: "boolean", description: "Add Source file and Source sheet columns (default true)." }
  }, required: ["files"], additionalProperties: false } } };
}

// ---------- Document processing: spreadsheets (edit · compare · check), mail merge, templates, scans ----------
// Deterministic tools: the AI decides WHAT to do, the Worker changes the data, so nothing is retyped.
// Results are new files saved to the agent's Files and attached to the reply; originals stay untouched.
const normKey = v => String(v ?? "").toLowerCase().replace(/\s+/g, " ").trim();
const isBlank = v => v === null || v === undefined || String(v).trim() === "";
function colIndex(header, name) {
  const s = String(name ?? "").trim();
  if (!s) return -1;
  const k = colKey(s);
  let i = header.findIndex(h => colKey(h) === k);
  if (i < 0) i = header.findIndex(h => colKey(h).includes(k) && k.length >= 3);
  if (i < 0 && /^[A-Z]{1,2}$/.test(s)) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; if (n - 1 < header.length) i = n - 1; }
  return i;
}
const cellNum = v => typeof v === "number" ? v : (v instanceof Date ? NaN : Number(String(v ?? "").replace(/[,₱$\s]/g, "")));
function rowMatches(row, header, w) {
  const i = colIndex(header, w.column);
  if (i < 0) throw new Error("Column not found: " + w.column + ". Columns: " + header.join(", "));
  const v = row[i], s = normKey(cellOut(v)), t = normKey(w.value), op = w.op || "equals";
  if (op === "blank") return isBlank(v);
  if (op === "not_blank") return !isBlank(v);
  if (op === "equals") return s === t;
  if (op === "not_equals") return s !== t;
  if (op === "contains") return s.includes(t);
  if (op === "not_contains") return !s.includes(t);
  if (op === "starts_with") return s.startsWith(t);
  if (op === "in") return (Array.isArray(w.values) ? w.values : String(w.value || "").split(",")).map(normKey).includes(s);
  const a = cellNum(v), b = Number(w.value);
  if (op === "gt") return a > b; if (op === "gte") return a >= b; if (op === "lt") return a < b; if (op === "lte") return a <= b;
  throw new Error("Unknown condition: " + op);
}
// Arithmetic on numbers only (+ - * / and brackets); Workers can't (and shouldn't) eval code.
function calc(src) {
  const t = src.match(/\d+(?:\.\d+)?|[-+*/()]/g) || []; let i = 0;
  const peek = () => t[i], take = () => t[i++];
  const factor = () => { const x = take(); if (x === "-") return -factor(); if (x === "+") return factor(); if (x === "(") { const v = expr(); take(); return v; } return Number(x); };
  const term = () => { let v = factor(); while (peek() === "*" || peek() === "/") { const o = take(), r = factor(); v = o === "*" ? v * r : v / r; } return v; };
  const expr = () => { let v = term(); while (peek() === "+" || peek() === "-") { const o = take(), r = term(); v = o === "+" ? v + r : v - r; } return v; };
  try { const v = expr(); return i === t.length ? v : NaN; } catch { return NaN; }
}
function evalFormula(expr, header, row) {
  let numeric = true;
  const filled = String(expr).replace(/\{([^}]+)\}/g, (_, name) => {
    const i = colIndex(header, name); if (i < 0) throw new Error("Column not found in formula: " + name);
    const v = cellOut(row[i]), n = cellNum(v);
    if (!Number.isFinite(n)) { numeric = false; return String(v); }
    return String(n);
  });
  const arithmetic = /[+\-*/]/.test(expr) && /^[\d\s+\-*/().]*$/.test(String(expr).replace(/\{[^}]+\}/g, "0"));
  if (arithmetic && !numeric) return ""; // a sum with a missing or non-number value stays blank
  if (numeric && /^[\d\s+\-*/().]+$/.test(filled) && /\d/.test(filled)) { const r = calc(filled); if (Number.isFinite(r)) return Math.round(r * 1e6) / 1e6; }
  return filled.replace(/\s+/g, " ").trim();
}
function titleCase(s) { return String(s).toLowerCase().replace(/(^|[\s\-'(/])(\p{L})/gu, (m, a, b) => a + b.toUpperCase()); }
async function loadSheet(env, agent, ref, sheetName) {
  const f = await findWorkFile(env, agent, ref);
  if (!f) throw new Error("File not found: " + ref + ". Give its /api/work-files/... link or exact file name.");
  if (!WORKBOOK_RE.test(f.name)) throw new Error(f.name + " is not a workbook (.xlsx or .csv).");
  const wb = await readWorkbook(new Uint8Array(await f.obj.arrayBuffer()), f.name, REPORT_LIMITS);
  const sheet = pickSheet(wb, sheetName);
  if (!sheet || !sheet.header.length) throw new Error(f.name + ": no table found.");
  return { f, wb, sheet };
}
const outName = (s, fallback) => (String(s || fallback).replace(/\.(xlsx|docx|pdf)$/i, "").replace(/[\\/:*?"<>|\r\n]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 80) || fallback);
async function saveXlsx(env, agent, title, sheets) {
  const bytes = buildXlsx({ title, blocks: [], sheets });
  const saved = await saveAgentFile(env, agent, bytes, title + ".xlsx", DOC_MIME.xlsx);
  return { kind: "file", ...saved, caption: title + ".xlsx" };
}
const tableRows = (header, rows) => [header, ...rows.map(r => header.map((_, i) => cellOut(r[i])))];

// --- edit_workbook ---
async function editWorkbook(env, agent, args = {}) {
  const { f, wb, sheet } = await loadSheet(env, agent, args.file, args.sheet);
  let header = [...sheet.header], rows = sheet.rows.map(r => [...r]), sheetName = sheet.name;
  const extra = [], log = [];
  const ops = Array.isArray(args.operations) ? args.operations.slice(0, 40) : [];
  if (!ops.length) return { ok: false, error: "Give at least one operation." };
  for (const o of ops) {
    const op = String(o?.op || "");
    const col = name => { const i = colIndex(header, name); if (i < 0) throw new Error("Column not found: " + name + ". Columns: " + header.join(", ")); return i; };
    const before = rows.length;
    if (op === "set_cell") { const n = Number(o.row); if (!(n >= 1 && n <= rows.length)) throw new Error("Row " + o.row + " is outside 1–" + rows.length + "."); rows[n - 1][col(o.column)] = o.value ?? ""; log.push("Set " + header[col(o.column)] + " of row " + n); }
    else if (op === "set_column") { const i = col(o.column); rows.forEach(r => { if (!o.where || rowMatches(r, header, o.where)) r[i] = o.value ?? ""; }); log.push("Set " + header[i] + (o.where ? " where " + o.where.column + " " + (o.where.op || "equals") + " " + (o.where.value ?? "") : " on every row")); }
    else if (op === "replace") {
      const idx = o.column ? [col(o.column)] : header.map((_, i) => i), find = String(o.find ?? ""), exact = o.match === "exact"; let n = 0;
      if (!find) throw new Error("replace needs 'find'.");
      for (const r of rows) for (const i of idx) { const v = r[i]; if (isBlank(v)) continue; const s = String(cellOut(v));
        if (exact ? normKey(s) === normKey(find) : s.toLowerCase().includes(find.toLowerCase())) { r[i] = exact ? (o.replace ?? "") : s.replace(new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi"), String(o.replace ?? "")); n++; } }
      log.push("Replaced \"" + find + "\" → \"" + (o.replace ?? "") + "\" in " + n + " cell" + (n === 1 ? "" : "s"));
    }
    else if (op === "fill_blanks") { const i = col(o.column); let n = 0; rows.forEach(r => { if (isBlank(r[i])) { r[i] = o.value ?? ""; n++; } }); log.push("Filled " + n + " blank " + header[i] + " cells"); }
    else if (op === "text_case") { const idx = o.column ? [col(o.column)] : header.map((_, i) => i), c = o.case || "trim";
      rows.forEach(r => idx.forEach(i => { if (typeof r[i] !== "string") return; let s = r[i].replace(/\s+/g, " ").trim(); r[i] = c === "upper" ? s.toUpperCase() : c === "lower" ? s.toLowerCase() : c === "title" ? titleCase(s) : s; }));
      log.push((c === "trim" ? "Trimmed spaces" : "Changed to " + c + " case") + (o.column ? " in " + header[idx[0]] : " in all columns")); }
    else if (op === "delete_rows" || op === "keep_rows") {
      if (o.duplicates) { const keys = (Array.isArray(o.duplicates) ? o.duplicates : [o.duplicates]).filter(x => x && x !== true).map(col), seen = new Set();
        rows = rows.filter(r => { const k = (keys.length ? keys : header.map((_, i) => i)).map(i => normKey(cellOut(r[i]))).join("\u0001"); if (seen.has(k)) return false; seen.add(k); return true; }); }
      else if (o.where) { const keep = op === "keep_rows"; rows = rows.filter(r => rowMatches(r, header, o.where) === keep); }
      else if (o.rows) { const del = new Set((Array.isArray(o.rows) ? o.rows : [o.rows]).map(Number)); rows = rows.filter((_, i) => !del.has(i + 1)); }
      else throw new Error(op + " needs where, duplicates or rows.");
      log.push((op === "keep_rows" ? "Kept matching rows, removed " : "Deleted ") + (before - rows.length) + " row" + (before - rows.length === 1 ? "" : "s") + (o.duplicates ? " (duplicates)" : ""));
    }
    else if (op === "sort") { const by = (Array.isArray(o.by) ? o.by : [{ column: o.column, dir: o.dir }]).map(b => ({ i: col(b.column), d: b.dir === "desc" ? -1 : 1 }));
      rows.sort((a, b) => { for (const { i, d } of by) { const x = cellOut(a[i]), y = cellOut(b[i]); const nx = cellNum(x), ny = cellNum(y);
        const c = isBlank(x) && isBlank(y) ? 0 : isBlank(x) ? 1 : isBlank(y) ? -1 : Number.isFinite(nx) && Number.isFinite(ny) ? nx - ny : String(x).localeCompare(String(y), "en", { numeric: true, sensitivity: "base" });
        if (c) return isBlank(x) || isBlank(y) ? c : c * d; } return 0; });
      log.push("Sorted by " + by.map(b => header[b.i] + (b.d < 0 ? " (Z→A)" : "")).join(", ")); }
    else if (op === "add_column") { const name = String(o.name || "New column").slice(0, 60); header.push(name);
      rows.forEach(r => { r[header.length - 1] = o.formula ? evalFormula(o.formula, header, r) : (o.value ?? ""); });
      if (Number.isFinite(Number(o.position))) { const to = Math.max(0, Math.min(header.length - 1, Number(o.position) - 1)), from = header.length - 1; header.splice(to, 0, header.splice(from, 1)[0]); rows.forEach(r => { const v = r[from]; r.splice(from, 1); r.splice(to, 0, v); }); }
      log.push("Added column " + name + (o.formula ? " = " + o.formula : "")); }
    else if (op === "delete_column") { const i = col(o.column); log.push("Deleted column " + header[i]); header.splice(i, 1); rows.forEach(r => r.splice(i, 1)); }
    else if (op === "rename_column") { const i = col(o.column); log.push("Renamed " + header[i] + " → " + o.to); header[i] = String(o.to || header[i]).slice(0, 60); }
    else if (op === "move_column") { const from = col(o.column), to = Math.max(0, Math.min(header.length - 1, Number(o.position || 1) - 1)); header.splice(to, 0, header.splice(from, 1)[0]); rows.forEach(r => { while (r.length < header.length) r.push(null); const v = r[from]; r.splice(from, 1); r.splice(to, 0, v); }); log.push("Moved " + header[to] + " to position " + (to + 1)); }
    else if (op === "rename_sheet") { sheetName = String(o.to || sheetName).slice(0, 31); log.push("Renamed sheet to " + sheetName); }
    else if (op === "split_by") { const i = col(o.column), groups = new Map(); rows.forEach(r => { const k = String(cellOut(r[i]) || "(blank)").slice(0, 31); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); });
      [...groups].slice(0, 40).forEach(([k, g]) => extra.push({ name: k, rows: tableRows(header, g) })); log.push("Split into " + Math.min(40, groups.size) + " sheets by " + header[i]); }
    else if (op === "summary") { const i = col(o.group_by), s = o.sum ? col(o.sum) : -1, groups = new Map();
      rows.forEach(r => { const k = String(cellOut(r[i]) || "(blank)"); const g = groups.get(k) || { n: 0, t: 0 }; g.n++; if (s >= 0) { const v = cellNum(r[s]); if (Number.isFinite(v)) g.t += v; } groups.set(k, g); });
      const list = [...groups].sort((a, b) => b[1].n - a[1].n);
      extra.push({ name: "Summary", rows: [[header[i], "Count", ...(s >= 0 ? ["Sum of " + header[s]] : [])], ...list.map(([k, g]) => [k, g.n, ...(s >= 0 ? [Math.round(g.t * 100) / 100] : [])]), ["TOTAL", rows.length, ...(s >= 0 ? [Math.round(list.reduce((a, [, g]) => a + g.t, 0) * 100) / 100] : [])]] });
      log.push("Added a summary by " + header[i]); }
    else throw new Error("Unknown operation: " + op);
  }
  const title = outName(args.file_name, f.name.replace(/\.[^.]+$/, "") + " (edited)");
  const others = args.keep_other_sheets === false ? [] : wb.sheets.filter(s => s !== sheet && !s.hidden && s.header.length).map(s => ({ name: s.name, rows: tableRows(s.header, s.rows) }));
  const attachment = await saveXlsx(env, agent, title, [{ name: sheetName, rows: tableRows(header, rows) }, ...extra, ...others]);
  return { ok: true, attachment, rows: rows.length, columns: header, changes: log,
    note: "Data, headers and sheets are kept; original colours, merged cells and column widths are not.", reply_rule: "Tell the owner the edited file is ready (attached) and list the changes made." };
}
// --- compare_workbooks ---
async function compareWorkbooks(env, agent, args = {}) {
  const A = await loadSheet(env, agent, args.old_file, args.old_sheet), B = await loadSheet(env, agent, args.new_file, args.new_sheet);
  const ha = A.sheet.header, hb = B.sheet.header;
  let keys = (Array.isArray(args.key_columns) ? args.key_columns : args.key_columns ? [args.key_columns] : []).map(String);
  if (!keys.length) { // the first column that is filled and mostly unique in both
    const cand = ha.filter(h => colIndex(hb, h) >= 0).find(h => { const i = colIndex(ha, h), vals = A.sheet.rows.map(r => normKey(cellOut(r[i]))).filter(Boolean); return vals.length > A.sheet.rows.length * 0.8 && new Set(vals).size > vals.length * 0.9; });
    if (!cand) return { ok: false, error: "Say which column(s) identify a row (e.g. Business Name). Columns: " + ha.join(", ") };
    keys = [cand];
  }
  const ka = keys.map(k => colIndex(ha, k)), kb = keys.map(k => colIndex(hb, k));
  if (ka.includes(-1) || kb.includes(-1)) return { ok: false, error: "Key column not found in both files. Old: " + ha.join(", ") + ". New: " + hb.join(", ") };
  const key = (r, ix) => ix.map(i => normKey(cellOut(r[i]))).join(" | ");
  const ma = new Map(), mb = new Map();
  A.sheet.rows.forEach(r => { const k = key(r, ka); if (k.replace(/[ |]/g, "") && !ma.has(k)) ma.set(k, r); });
  B.sheet.rows.forEach(r => { const k = key(r, kb); if (k.replace(/[ |]/g, "") && !mb.has(k)) mb.set(k, r); });
  const shared = ha.filter(h => colIndex(hb, h) >= 0 && !keys.some(k => colKey(k) === colKey(h)));
  const added = [...mb].filter(([k]) => !ma.has(k)).map(([, r]) => r), removed = [...ma].filter(([k]) => !mb.has(k)).map(([, r]) => r), changed = [];
  let same = 0;
  for (const [k, ra] of ma) { const rb = mb.get(k); if (!rb) continue; let diff = false;
    for (const h of shared) { const x = cellOut(ra[colIndex(ha, h)]), y = cellOut(rb[colIndex(hb, h)]); if (normKey(x) !== normKey(y)) { diff = true; changed.push([...keys.map((_, j) => cellOut(rb[kb[j]])), h, x, y]); } }
    if (!diff) same++; }
  const title = outName(args.file_name, "Comparison " + A.f.name.replace(/\.[^.]+$/, "") + " vs " + B.f.name.replace(/\.[^.]+$/, ""));
  const attachment = await saveXlsx(env, agent, title, [
    { name: "Summary", rows: [["", "Count"], ["Old file: " + A.f.name + " › " + A.sheet.name, A.sheet.rows.length], ["New file: " + B.f.name + " › " + B.sheet.name, B.sheet.rows.length], ["Matched by", keys.join(" + ")], ["New (only in new file)", added.length], ["Removed (only in old file)", removed.length], ["Changed", new Set(changed.map(c => c.slice(0, keys.length).join("|"))).size], ["Unchanged", same]] },
    { name: "New", rows: tableRows(hb, added) }, { name: "Removed", rows: tableRows(ha, removed) },
    { name: "Changed", rows: [[...keys, "Column", "Old value", "New value"], ...changed] }]);
  return { ok: true, attachment, matched_by: keys, new: added.length, removed: removed.length, changed_rows: new Set(changed.map(c => c.slice(0, keys.length).join("|"))).size, unchanged: same,
    reply_rule: "Tell the owner the comparison file is ready (attached) with these counts." };
}
// --- check_workbook ---
async function checkWorkbook(env, agent, args = {}) {
  const { f, sheet } = await loadSheet(env, agent, args.file, args.sheet);
  const header = sheet.header, rows = sheet.rows.map(r => header.map((_, i) => r[i] ?? null)), issues = [];
  const n = rows.length, fix = args.fix !== false;
  const required = (Array.isArray(args.required_columns) && args.required_columns.length ? args.required_columns.map(c => colIndex(header, c)).filter(i => i >= 0)
    : header.map((_, i) => i).filter(i => rows.filter(r => !isBlank(r[i])).length >= n * 0.8));
  rows.forEach((r, ri) => required.forEach(i => { if (isBlank(r[i])) issues.push([ri + 1, header[i], "", "Blank in a column that is usually filled"]); }));
  // extra spaces
  rows.forEach((r, ri) => r.forEach((v, i) => { if (typeof v === "string" && v !== v.replace(/\s+/g, " ").trim()) issues.push([ri + 1, header[i], v, "Extra spaces"]); }));
  // the same value spelled differently (case, spaces, punctuation)
  const fixes = new Map();
  header.forEach((h, i) => {
    const groups = new Map();
    rows.forEach(r => { const v = r[i]; if (typeof v !== "string" || isBlank(v)) return; const k = colKey(v); if (!k) return; const g = groups.get(k) || new Map(); const s = v.replace(/\s+/g, " ").trim(); g.set(s, (g.get(s) || 0) + 1); groups.set(k, g); });
    for (const g of groups.values()) if (g.size > 1) { const best = [...g].sort((a, b) => b[1] - a[1])[0][0]; for (const [s] of g) if (s !== best) { fixes.set(i + "\u0001" + s, best); issues.push(["", h, s, "Spelled differently from \"" + best + "\" (" + g.get(best) + "×)"]); } }
  });
  // duplicates
  const keyCols = (Array.isArray(args.key_columns) && args.key_columns.length ? args.key_columns.map(c => colIndex(header, c)).filter(i => i >= 0) : header.map((_, i) => i));
  const seen = new Map(), dupRows = new Set();
  rows.forEach((r, ri) => { const k = keyCols.map(i => normKey(cellOut(r[i]))).join("\u0001"); if (!k.replace(/\u0001/g, "")) return; if (seen.has(k)) { dupRows.add(ri); issues.push([ri + 1, keyCols.map(i => header[i]).join(" + "), keyCols.map(i => cellOut(r[i])).join(" | ").slice(0, 120), "Duplicate of row " + (seen.get(k) + 1)]); } else seen.set(k, ri); });
  // numbers stored as text in a mostly-number column
  header.forEach((h, i) => { const vals = rows.map(r => r[i]).filter(v => !isBlank(v)); const nums = vals.filter(v => typeof v === "number").length;
    if (nums >= vals.length * 0.7 && nums < vals.length) rows.forEach((r, ri) => { const v = r[i]; if (!isBlank(v) && typeof v !== "number") issues.push([ri + 1, h, cellOut(v), "Not a number in a number column"]); }); });
  const sheets = [{ name: "Issues", rows: [["Data row", "Column", "Value", "Issue"], ...issues.slice(0, 5000)] }];
  if (fix) {
    const cleaned = rows.filter((_, ri) => !(args.remove_duplicates !== false && dupRows.has(ri))).map(r => r.map((v, i) => { if (typeof v !== "string") return cellOut(v); const s = v.replace(/\s+/g, " ").trim(); return fixes.get(i + "\u0001" + s) || s; }));
    sheets.unshift({ name: "Cleaned", rows: [header, ...cleaned] });
  }
  const title = outName(args.file_name, f.name.replace(/\.[^.]+$/, "") + " (checked)");
  const attachment = await saveXlsx(env, agent, title, sheets);
  const count = t => issues.filter(x => x[3].startsWith(t)).length;
  return { ok: true, attachment, rows: n, issues: issues.length, blanks: count("Blank"), extra_spaces: count("Extra"), spelling_variants: count("Spelled"), duplicates: dupRows.size, not_numbers: count("Not a number"),
    fixed_copy: fix ? "Cleaned sheet: spaces trimmed, spellings unified to the most common form" + (args.remove_duplicates !== false ? ", duplicate rows removed" : "") + ". Blanks are listed, not filled." : "none",
    reply_rule: "Tell the owner the check is done (file attached), with these counts and what the Cleaned sheet fixed." };
}

// --- mail merge / fill a template ---
// Fills {{Column}} placeholders in a Word document's XML. A placeholder Word split over several runs still works:
// the paragraph's text is put into its first run (that run's formatting is used for the whole paragraph).
function fillWordXml(xml, lookup, seen) {
  return xml.replace(/<w:p[ >][\s\S]*?<\/w:p>/g, p => {
    const ts = [...p.matchAll(/<w:t(?: [^>]*)?>([\s\S]*?)<\/w:t>/g)];
    const text = ts.map(m => m[1]).join("");
    if (!/\{\{[\s\S]*?\}\}/.test(xmlText(text))) return p;
    const plain = xmlText(text).replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (_, name) => { seen.add(name); const v = lookup(name); return v === undefined ? "{{" + name + "}}" : String(v); });
    let first = true;
    return p.replace(/<w:t(?: [^>]*)?>[\s\S]*?<\/w:t>/g, () => { if (!first) return "<w:t></w:t>"; first = false; return '<w:t xml:space="preserve">' + xmlEsc(plain) + "</w:t>"; });
  });
}
async function unzipAll(bytes) { // every entry with its full path (for rebuilding a .docx)
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), dec = new TextDecoder(), out = [];
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error("Not a valid Word file.");
  let p = dv.getUint32(eocd + 16, true);
  const count = dv.getUint16(eocd + 10, true);
  for (let n = 0; n < count && dv.getUint32(p, true) === 0x02014b50; n++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
    p += 46 + nlen + xlen + clen;
    if (name.endsWith("/")) continue;
    const start = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), data = bytes.subarray(start, start + csize);
    out.push({ name, data: method === 8 ? await inflateRaw(data) : data.slice() });
  }
  return out;
}
// A plain-text template becomes a simple Word template (one paragraph per line).
function textTemplateDocx(text) { return buildDocx({ title: "", blocks: String(text).split(/\r?\n/).map(line => ({ type: "paragraph", text: line || " " })) }); }
async function mailMerge(env, agent, args = {}) {
  // the rows: a workbook (one document per row) or the values for one document
  let header = [], rows = [], source = "";
  if (args.data_file) { const { f, sheet } = await loadSheet(env, agent, args.data_file, args.sheet); header = sheet.header; rows = sheet.rows; source = f.name + " › " + sheet.name;
    if (args.where) rows = rows.filter(r => rowMatches(r, header, args.where)); }
  else if (args.values && typeof args.values === "object") { header = Object.keys(args.values); rows = [header.map(k => args.values[k])]; source = "the values given"; }
  else return { ok: false, error: "Give data_file (a workbook, one document per row) or values (for one document)." };
  if (!rows.length) return { ok: false, error: "No rows to merge" + (args.where ? " after the filter." : ".") };
  rows = rows.slice(0, 500);
  let tplBytes, tplName = "template";
  if (args.template_file) { const t = await findWorkFile(env, agent, args.template_file); if (!t) return { ok: false, error: "Template not found: " + args.template_file };
    if (!/\.docx$/i.test(t.name)) return { ok: false, error: "The template must be a Word .docx file with {{Column}} placeholders (or give template_text)." };
    tplBytes = new Uint8Array(await t.obj.arrayBuffer()); tplName = t.name; }
  else if (args.template_text) tplBytes = textTemplateDocx(args.template_text);
  else return { ok: false, error: "Give template_file (.docx with {{Column}} placeholders) or template_text." };
  const parts = await unzipAll(tplBytes), doc = parts.find(x => x.name === "word/document.xml");
  if (!doc) return { ok: false, error: "That Word file has no document body." };
  const xml = new TextDecoder().decode(doc.data);
  const bodyStart = xml.indexOf(">", xml.indexOf("<w:body")) + 1, sect = xml.lastIndexOf("<w:sectPr"), bodyEnd = xml.lastIndexOf("</w:body>");
  const inner = xml.slice(bodyStart, sect > bodyStart ? sect : bodyEnd), tail = xml.slice(sect > bodyStart ? sect : bodyEnd);
  const seen = new Set(), missing = new Set(), pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const fmt = v => { const x = cellOut(v); return typeof x === "number" ? (Number.isInteger(x) ? String(x) : x.toLocaleString("en-US", { maximumFractionDigits: 2 })) : String(x); };
  const bodies = rows.map(r => fillWordXml(inner, name => { const i = colIndex(header, name); if (i < 0) { missing.add(name); return undefined; } return fmt(r[i]); }, seen));
  const merged = xml.slice(0, bodyStart) + bodies.join(pageBreak) + tail;
  // header/footer placeholders are filled from the first row (they repeat on every page)
  const out = parts.map(x => x.name === "word/document.xml" ? { name: x.name, data: merged }
    : /^word\/(header|footer)\d*\.xml$/.test(x.name) ? { name: x.name, data: fillWordXml(new TextDecoder().decode(x.data), name => { const i = colIndex(header, name); return i < 0 ? undefined : fmt(rows[0][i]); }, seen) } : x);
  if (!seen.size) return { ok: false, error: "No {{Column}} placeholders found in the template. Put the column names in double braces, e.g. {{Business Name}}." };
  const title = outName(args.file_name, rows.length > 1 ? "Merged " + tplName.replace(/\.[^.]+$/, "") : tplName.replace(/\.[^.]+$/, "") + " (filled)");
  const bytes = zipStore(out);
  const saved = await saveAgentFile(env, agent, bytes, title + ".docx", DOC_MIME.docx);
  return { ok: true, attachment: { kind: "file", ...saved, caption: title + ".docx" }, documents: rows.length, from: source, placeholders: [...seen], not_found: [...missing],
    reply_rule: "Tell the owner the merged Word file is ready (attached): one page per row, how many documents" + (missing.size ? ", and that these placeholders had no matching column: " + [...missing].join(", ") : "") + ". It prints as one file; Save as PDF from Word if needed." };
}
// --- scanned paper / photo / PDF → spreadsheet (Gemini reads it) ---
async function extractTable(env, agent, args = {}) {
  const f = await findWorkFile(env, agent, args.file);
  if (!f) return { ok: false, error: "File not found: " + args.file };
  const type = f.obj.httpMetadata?.contentType || "", isPdf = /pdf/.test(type) || /\.pdf$/i.test(f.name);
  if (!isPdf && !/^image\/(png|jpe?g|webp|heic|heif)$/.test(type)) return { ok: false, error: "Use a PDF or a photo (PNG/JPG/WebP)." };
  const route = await aiRoute(env);
  if (route.mode !== "gateway") return { ok: false, error: "Reading scans needs the Cloudflare AI Gateway route and a Gemini chat model." };
  const row = await env.DB.prepare("SELECT model FROM offic8_models WHERE provider='google-ai-studio' AND kind='chat' ORDER BY (alias='universal-1') DESC, alias LIMIT 1").first();
  if (!row) return { ok: false, error: "Add a Gemini chat model in API Management to read scans." };
  const bytes = new Uint8Array(await f.obj.arrayBuffer());
  if (bytes.byteLength > 15 * 1024 * 1024) return { ok: false, error: "The file is over 15 MB." };
  let b64 = ""; for (let i = 0; i < bytes.length; i += 0x8000) b64 += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  const d = await gwFetch(env, route, "google-ai-studio/v1beta/models/" + encodeURIComponent(row.model) + ":generateContent", { agent, timeout: 120000, retries: 1, body: { contents: [{ parts: [
    { inline_data: { mime_type: isPdf ? "application/pdf" : type, data: btoa(b64) } },
    { text: "Copy the table(s) in this document into JSON exactly as written: {\"tables\":[{\"name\":\"short sheet name\",\"columns\":[\"...\"],\"rows\":[[\"...\"]]}]}. One row per line of the table, every column, values as written (numbers without currency signs or thousands separators). Leave a cell \"\" if it is empty or unreadable; never guess. " + (args.instructions ? "Owner's notes: " + String(args.instructions).slice(0, 500) : "") }
  ] }], generationConfig: { temperature: 0, responseMimeType: "application/json" } } });
  const text = (d?.candidates?.[0]?.content?.parts || []).map(p => p.text || "").join("");
  const v = parseJsonLoose(text), tables = (Array.isArray(v?.tables) ? v.tables : []).filter(t => Array.isArray(t.columns) && Array.isArray(t.rows) && t.rows.length);
  if (!tables.length) return { ok: false, error: "No table could be read from " + f.name + "." };
  const num = x => { const s = String(x ?? "").trim(); return /^-?\d+(\.\d+)?$/.test(s) && !/^0\d/.test(s) ? Number(s) : s; };
  const sheets = tables.slice(0, 10).map((t, i) => ({ name: String(t.name || "Table " + (i + 1)).slice(0, 31), rows: [t.columns.map(String), ...t.rows.slice(0, 5000).map(r => (Array.isArray(r) ? r : []).map(num))] }));
  const title = outName(args.file_name, f.name.replace(/\.[^.]+$/, "") + " (table)");
  const attachment = await saveXlsx(env, agent, title, sheets);
  return { ok: true, attachment, tables: sheets.map(s => s.name + ": " + (s.rows.length - 1) + " rows × " + s.rows[0].length + " columns"),
    reply_rule: "Tell the owner the spreadsheet is ready (attached), what was read, and that it was read by AI from a scan, so it should be spot-checked against the paper." };
}
const DOC_TOOL_FNS = { edit_workbook: editWorkbook, compare_workbooks: compareWorkbooks, check_workbook: checkWorkbook, mail_merge: mailMerge, extract_table: extractTable };
function docTools() {
  const W = { type: "object", additionalProperties: true, properties: { column: { type: "string" }, op: { type: "string", enum: ["equals", "not_equals", "contains", "not_contains", "starts_with", "in", "blank", "not_blank", "gt", "gte", "lt", "lte"] }, value: { type: "string" }, values: { type: "array", items: { type: "string" } } } };
  return [
    { type: "function", function: { name: "edit_workbook", description: "Edit an existing Excel/CSV file without retyping it: change cells or columns, find & replace, fill blanks, fix case/spaces, delete or keep rows by a rule or duplicates, sort, add a column (value or formula like {Qty}*{Price}), delete/rename/move columns, split into sheets by a column, add a summary sheet. Returns a new .xlsx (data kept, styling not); the original is untouched. Columns are named by their header (or letter).", parameters: { type: "object", properties: {
      file: { type: "string", description: "The workbook's /api/work-files/... link or file name." }, sheet: { type: "string", description: "Sheet to edit (default: the largest)." }, file_name: { type: "string" },
      keep_other_sheets: { type: "boolean", description: "Copy the workbook's other sheets too (default true)." },
      operations: { type: "array", description: "Applied in order.", items: { type: "object", additionalProperties: true, properties: {
        op: { type: "string", enum: ["set_cell", "set_column", "replace", "fill_blanks", "text_case", "delete_rows", "keep_rows", "sort", "add_column", "delete_column", "rename_column", "move_column", "rename_sheet", "split_by", "summary"] },
        column: { type: "string" }, row: { type: "number", description: "Data row number (1 = first row under the header)." }, value: {}, find: { type: "string" }, replace: { type: "string" }, match: { type: "string", enum: ["contains", "exact"] },
        case: { type: "string", enum: ["upper", "lower", "title", "trim"] }, where: W, duplicates: { type: "array", items: { type: "string" }, description: "Columns that make a row a duplicate (empty array = whole row)." }, rows: { type: "array", items: { type: "number" } },
        by: { type: "array", items: { type: "object", properties: { column: { type: "string" }, dir: { type: "string", enum: ["asc", "desc"] } } } }, dir: { type: "string", enum: ["asc", "desc"] },
        name: { type: "string" }, formula: { type: "string", description: "e.g. {Qty} * {Price}, or text like {Last Name}, {First Name}" }, position: { type: "number" }, to: { type: "string" }, group_by: { type: "string" }, sum: { type: "string" } } } } }, required: ["file", "operations"] } } },
    { type: "function", function: { name: "compare_workbooks", description: "Compare an old and a new list (e.g. last month's vs this month's): sheets for New rows, Removed rows, Changed values (old → new) and a Summary. Rows are matched by key column(s) such as Business Name.", parameters: { type: "object", properties: {
      old_file: { type: "string" }, new_file: { type: "string" }, old_sheet: { type: "string" }, new_sheet: { type: "string" }, key_columns: { type: "array", items: { type: "string" }, description: "Column(s) that identify a row (default: a unique column found in both)." }, file_name: { type: "string" } }, required: ["old_file", "new_file"] } } },
    { type: "function", function: { name: "check_workbook", description: "Quality-check a spreadsheet: blanks in columns that should be filled, extra spaces, the same value spelled differently (e.g. Barangay names), duplicate rows, text in number columns. Returns an Issues sheet and a Cleaned copy (spaces trimmed, spellings unified, duplicates removed).", parameters: { type: "object", properties: {
      file: { type: "string" }, sheet: { type: "string" }, required_columns: { type: "array", items: { type: "string" } }, key_columns: { type: "array", items: { type: "string" }, description: "Columns that define a duplicate (default: the whole row)." },
      fix: { type: "boolean", description: "Add the Cleaned sheet (default true)." }, remove_duplicates: { type: "boolean", description: "Remove duplicate rows in the Cleaned sheet (default true)." }, file_name: { type: "string" } }, required: ["file"] } } },
    { type: "function", function: { name: "mail_merge", description: "Make documents from a template: a Word .docx (or plain text) with {{Column Name}} placeholders, filled once per spreadsheet row (e.g. a Final Notice for every business on the list) into ONE Word file, one page per row; or filled once from given values (one letter, transmittal or form). Keeps the template's layout.", parameters: { type: "object", properties: {
      template_file: { type: "string", description: "The .docx template's link or file name." }, template_text: { type: "string", description: "Or the template as text with {{Column}} placeholders." },
      data_file: { type: "string", description: "Workbook with one row per document." }, sheet: { type: "string" }, where: W,
      values: { type: "object", additionalProperties: true, description: "For ONE document: {\"Column\": \"value\", …} instead of data_file." }, file_name: { type: "string" } } } } },
    { type: "function", function: { name: "extract_table", description: "Turn a scanned PDF or a photo of a table/list/form into an Excel file (read by Gemini; ask the owner to spot-check it).", parameters: { type: "object", properties: {
      file: { type: "string" }, instructions: { type: "string", description: "Optional: which table, which columns." }, file_name: { type: "string" } }, required: ["file"] } } }
  ];
}
async function docToolCall(env, agent, name, args, sink) {
  let out;
  try { out = await DOC_TOOL_FNS[name](env, agent, args || {}); }
  catch (error) { return { ok: false, error: String(error?.message || error).slice(0, 400) }; }
  if (out?.attachment) sink.push(out.attachment);
  return out?.attachment ? { ...out, attachment: undefined, file: { name: out.attachment.name, url: out.attachment.url } } : out;
}

async function reportsApi(request, env, url) {
  const p = url.pathname;
  let b = {};
  if (request.method === "POST") { try { b = await request.json(); } catch { return json({ error: "Request body must be valid JSON." }, 400); } }
  if (p === "/api/reports/insights" && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    if (!b.facts || typeof b.facts !== "object") return json({ error: "facts are required." }, 400);
    try { return json({ ok: true, ...(await reportInsights(env, AGENTS.has(b.agent) ? b.agent : "analyst", b.facts, b.focus || "")) }); }
    catch (error) { return json({ error: String(error.message || error).slice(0, 300) }, 502); }
  }
  if (p === "/api/reports/telegram" && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    const tg = await getSetting(env, "telegram", {}, true) || {};
    if (!env.TELEGRAM_BOT_TOKEN || !tg.chatId) return json({ error: "Telegram is not linked yet (Settings › API Management › Telegram)." }, 400);
    const f = await findWorkFile(env, String(b.agent || "analyst"), "/api/work-files/" + String(b.agent || "") + "/" + String(b.id || ""));
    if (!f) return json({ error: "File not found." }, 404);
    await telegramSendFile(env, tg.chatId, f.agent, { url: "/api/work-files/" + f.agent + "/" + f.id, name: f.name, mime: f.obj.httpMetadata?.contentType || "application/pdf" });
    if (b.caption) await telegramSend(env, "📊 " + String(b.caption).slice(0, 300)).catch(() => {});
    return json({ ok: true });
  }
  if (p === "/api/reports/telegram-text" && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    const text = String(b.text || "").trim().slice(0, 3800);
    if (!text) return json({ error: "Nothing to send." }, 400);
    const ok = await telegramSend(env, text).catch(() => false);
    return ok ? json({ ok: true }) : json({ error: "Telegram is not linked yet." }, 400);
  }
  if (p === "/api/reports/make" && request.method === "POST") {
    const agent = AGENTS.has(b.agent) ? b.agent : "analyst";
    const out = await makeWorkbookReport(env, agent, { ...(b.options || {}), file: b.file || b.id, insights: b.insights === true, save_to_source: true });
    return json(out, out.ok ? 200 : 400);
  }
  return json({ error: "Not found." }, 404);
}
// ---------- Night projects: agents work one after another overnight, each building on the others ----------
// Stored in the "night-projects" setting. One step runs per night tick (every 15 minutes, 12:00-5:45 AM PH);
// the last step's file and summary go to the owner's Telegram with the 5:00 AM morning report.
async function nightProjects(env) { const v = await getSetting(env, "night-projects", [], true); return Array.isArray(v) ? v : []; }
async function addNightProject(env, { title, brief = "", steps = [] }) {
  title = String(title || "").trim().slice(0, 160);
  const clean = (Array.isArray(steps) ? steps : []).slice(0, 10).map(s => ({ agent: String(s?.agent || "").toLowerCase(), title: String(s?.title || "").trim().slice(0, 160), instructions: String(s?.instructions || "").trim().slice(0, 6000), status: "pending" })).filter(s => AGENTS.has(s.agent) && s.title && s.instructions);
  if (!title || !clean.length) throw new Error("A night project needs a title and at least one step (agent, title, instructions).");
  const list = (await nightProjects(env)).filter(p => p.status !== "delivered" || Date.now() - Date.parse(p.created_at) < 14 * 864e5);
  const p = { id: crypto.randomUUID(), title, brief: String(brief || "").slice(0, 6000), steps: clean, status: "queued", created_at: new Date().toISOString() };
  list.push(p); await putSetting(env, "night-projects", list.slice(-20));
  return p;
}
async function runNightProjectStep(env) {
  const list = await nightProjects(env);
  const p = list.find(x => x.status === "queued" || x.status === "running");
  if (!p) return false;
  const i = p.steps.findIndex(s => s.status === "pending");
  if (i < 0) { p.status = "done"; await putSetting(env, "night-projects", list); return false; }
  const step = p.steps[i]; p.status = "running"; step.status = "running"; step.started_at = new Date().toISOString();
  await putSetting(env, "night-projects", list);
  const earlier = p.steps.slice(0, i).filter(s => s.result).map(s => "--- " + agentName(s.agent) + " — " + s.title + " ---\n" + s.result).join("\n\n");
  const ref = ("PROJECT: " + p.title + (p.brief ? "\n\nBRIEF FROM THE OWNER:\n" + p.brief : "") + (earlier ? "\n\nWORK DONE SO FAR BY YOUR TEAMMATES (build on it, don't repeat it):\n" + earlier : "")).slice(0, 60000);
  const last = i === p.steps.length - 1;
  const r = await runSpecialistTask(env, step.agent, step.title, step.instructions + "\n\nThis is step " + (i + 1) + " of " + p.steps.length + " of a team night project." + (last ? " You are the last step: compile the team's work into the final deliverable." : " The next teammate will build on your answer, so be concrete and complete."), null, { assignedBy: "you", referenceText: ref }).catch(error => ({ ok: false, error: String(error?.message || error) }));
  step.status = r.ok ? "done" : "failed"; step.finished_at = new Date().toISOString();
  step.result = String(r.ok ? r.result : "FAILED: " + (r.error || "unknown error")).slice(0, 8000);
  step.files = (r.files || []).map(f => ({ name: f.name, url: f.url, mime: f.mime }));
  step.task_id = r.task_id || null;
  if (last) p.status = "done";
  await putSetting(env, "night-projects", list);
  return true;
}
async function deliverNightProjects(env) {
  const list = await nightProjects(env);
  let changed = false;
  for (const p of list.filter(x => x.status === "done" && !x.delivered_at)) {
    const fin = p.steps[p.steps.length - 1], files = p.steps.flatMap(s => s.files || []);
    const failed = p.steps.filter(s => s.status === "failed").map(s => agentName(s.agent));
    const ok = await telegramSend(env, "🌙 Night project ready: " + p.title + "\n\n" + telegramPlain(String(fin?.result || "").slice(0, 3000)) + (failed.length ? "\n\n⚠️ Steps that failed: " + failed.join(", ") : "") + "\n\nEvery step's work is in the agents' Inbox.").catch(() => false);
    if (!ok) continue;
    const tg = await getSetting(env, "telegram", {}, true) || {};
    for (const f of files.slice(-4)) await telegramSendFile(env, tg.chatId, fin.agent, f).catch(() => {});
    p.delivered_at = new Date().toISOString(); p.status = "delivered"; changed = true;
  }
  if (changed) await putSetting(env, "night-projects", list);
}
async function nightProjectsApi(request, env, url) {
  if (request.method === "GET") return json(await nightProjects(env));
  const e = await adminRequired(request, env); if (e) return e;
  if (request.method === "POST") { let b = {}; try { b = await request.json(); } catch {} try { return json({ ok: true, project: await addNightProject(env, b) }); } catch (error) { return json({ error: error.message }, 400); } }
  return json({ error: "Method not allowed." }, 405);
}
// Once per Philippine day, summarize the previous day's saved office conversations.
// Ollama on the primary PC is preferred; the configured Analyst model is the fallback.
// Memory candidates must pass Inspector review and remain pending until the owner approves them.
async function dailyConversationLearning(env, todayPH) {
  await ensureLearningTables(env);
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_conversation_learning_runs (run_date TEXT PRIMARY KEY, status TEXT NOT NULL, summary TEXT, source_count INTEGER NOT NULL DEFAULT 0, model TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)").run();
  const runDate = phParts(new Date(Date.parse(String(todayPH) + "T12:00:00+08:00") - 86400000)).date;
  const start = new Date(runDate + "T00:00:00+08:00").toISOString();
  const end = new Date(Date.parse(start) + 86400000).toISOString();
  const now = new Date().toISOString();
  await env.DB.prepare("INSERT OR IGNORE INTO offic8_conversation_learning_runs (run_date,status,created_at,updated_at) VALUES (?,'processing',?,?)").bind(runDate, now, now).run();
  const run = await env.DB.prepare("SELECT status,updated_at FROM offic8_conversation_learning_runs WHERE run_date=?").bind(runDate).first();
  if (run?.status === "complete") return { ok: true, skipped: true, run_date: runDate };
  if (run?.status === "processing" && run.updated_at !== now && Date.now() - Date.parse(run.updated_at) < 20 * 60000) return { ok: true, skipped: true, run_date: runDate };
  await env.DB.prepare("UPDATE offic8_conversation_learning_runs SET status='processing',updated_at=? WHERE run_date=?").bind(now, runDate).run();
  try {
    const rows = (await env.DB.prepare("SELECT m.id,m.conversation_id,m.sender,m.text,m.created_at,c.kind FROM offic8_messages m LEFT JOIN offic8_conversations c ON c.id=m.conversation_id WHERE m.created_at>=? AND m.created_at<? AND COALESCE(c.kind,'direct')!='app' ORDER BY m.created_at ASC LIMIT 200").bind(start, end).all()).results || [];
    if (!rows.length) {
      const summary = "No saved office conversations were recorded on " + runDate + ".";
      await env.DB.prepare("UPDATE offic8_conversation_learning_runs SET status='complete',summary=?,source_count=0,model='none',updated_at=? WHERE run_date=?").bind(summary, new Date().toISOString(), runDate).run();
      await env.DB.prepare("INSERT INTO offic8_learning_log (id,run_date,agent_id,topic,outcome,detail,created_at) VALUES (?,?,?,?,?,?,?)")
        .bind(crypto.randomUUID(), runDate, "secretary", "Daily conversation digest", "summary", summary, new Date().toISOString()).run();
      return { ok: true, run_date: runDate, source_count: 0 };
    }
    const transcript = rows.map(m => "[" + m.id + "] " + m.created_at + " [" + (m.kind || "direct") + "] " + m.sender + ": " + String(m.text || "").replace(/\s+/g, " ").slice(0, 650)).join("\n").slice(0, 11000);
    const system = "You are the OFFIC8 daily conversation archivist. Summarize the team's actual conversations and identify at most five durable, useful learning candidates. Return one JSON object with keys summary and candidates. Each candidate has agent_id, category, title, summary, content, source_ids. agent_id must be one of: " + [...AGENTS].join(", ") + ". Categories: preference, decision, workflow, verified_fact, lesson, follow_up. Only extract information directly supported by the cited message IDs. Do not infer facts, invent work, or turn casual jokes into memories. Exclude passwords, API keys, credentials, sensitive personal data, medical details, and temporary small talk. If nothing is durable, return an empty candidates array. Keep the summary under 1,200 characters and candidate content under 900 characters.";
    const user = "Conversation date: " + runDate + " (Philippine time).\nMessage count: " + rows.length + "\n\nSAVED CONVERSATIONS:\n" + transcript;
    let data = null, model = "local:qwen2.5:3b";
    const local = await primaryLocalGenerate(env, system, user);
    if (local) { try { data = parseJsonLoose(local.text); model = local.model; } catch {} }
    if (!data || typeof data.summary !== "string" || !Array.isArray(data.candidates)) {
      const cloud = await agentJsonRun(env, "analyst", system, user, 1800);
      data = cloud.json; model = cloud.model || "analyst";
    }
    const summary = String(data.summary || "").trim().slice(0, 1200);
    if (!summary) throw new Error("The daily conversation summary was empty.");
    const valid = (Array.isArray(data.candidates) ? data.candidates : []).slice(0, 5).map(x => ({
      agent_id: String(x?.agent_id || "").toLowerCase(),
      category: String(x?.category || "lesson").slice(0, 40),
      title: String(x?.title || "").trim().slice(0, 160),
      summary: String(x?.summary || "").trim().slice(0, 500),
      content: String(x?.content || "").trim().slice(0, 900),
      source_ids: Array.isArray(x?.source_ids) ? x.source_ids.map(String).filter(id => rows.some(m => m.id === id)).slice(0, 12) : []
    })).filter(x => AGENTS.has(x.agent_id) && x.title && x.summary && x.content && x.source_ids.length);
    let reviewed = [];
    if (valid.length) {
      try {
        const review = await agentJsonRun(env, "inspector",
          "You are the OFFIC8 Inspector reviewing proposed long-term agent memories. Approve only candidates that are directly supported by the supplied conversation messages, are useful and durable, belong to the stated agent, and contain no sensitive personal data or secrets. Reject guesses, temporary chatter, vague advice, unsupported claims, or duplicates. Return JSON: {reviews:[{index,approved,note}]}. Index is zero-based and must match the candidate array position.",
          JSON.stringify({ candidates: valid, evidence: transcript.slice(0, 18000) }), 1400);
        reviewed = Array.isArray(review.json?.reviews) ? review.json.reviews : [];
      } catch (error) {
        console.warn("Inspector memory review unavailable; digest will be saved without candidates", String(error?.message || error).slice(0, 200));
      }
    }
    const stamp = new Date().toISOString(), inserts = [];
    for (let i = 0; i < valid.length; i++) {
      const candidate = valid[i], verdict = reviewed.find(v => Number(v.index) === i);
      if (verdict?.approved !== true) continue;
      const sourceConversations = [...new Set(candidate.source_ids.map(id => rows.find(m => m.id === id)?.conversation_id).filter(Boolean))];
      const sources = sourceConversations.map(conversationId => ({ title: "Saved conversation " + conversationId + " (" + runDate + ")", url: "/api/conversations/" + encodeURIComponent(conversationId) + "/messages", message_ids: candidate.source_ids.filter(id => rows.some(m => m.id === id && m.conversation_id === conversationId)) }));
      const reviews = [{ judge: "inspector", verdict: "approved", score: 10, note: String(verdict.note || "Supported by source messages.").slice(0, 500) }];
      inserts.push(env.DB.prepare("INSERT INTO offic8_knowledge (id,agent_id,topic,level,title,summary,content,sources,status,reviews,run_date,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)")
        .bind(crypto.randomUUID(), candidate.agent_id, "daily-conversation-memory:" + candidate.category, "LOW", candidate.title, candidate.summary, candidate.content, JSON.stringify(sources), "pending", JSON.stringify(reviews), runDate, stamp, stamp));
    }
    if (inserts.length) await env.DB.batch(inserts);
    await env.DB.prepare("UPDATE offic8_conversation_learning_runs SET status='complete',summary=?,source_count=?,model=?,updated_at=? WHERE run_date=?")
      .bind(summary, rows.length, model, stamp, runDate).run();
    await env.DB.prepare("INSERT INTO offic8_learning_log (id,run_date,agent_id,topic,outcome,detail,created_at) VALUES (?,?,?,?,?,?,?)")
      .bind(crypto.randomUUID(), runDate, "secretary", "Daily conversation digest", "summary", summary + (inserts.length ? " | " + inserts.length + " Inspector-approved memory candidate(s) await owner approval." : " | No memory candidates passed Inspector review."), stamp).run();
    return { ok: true, run_date: runDate, source_count: rows.length, candidates_pending: inserts.length, model };
  } catch (error) {
    await env.DB.prepare("UPDATE offic8_conversation_learning_runs SET status='failed',updated_at=? WHERE run_date=?").bind(new Date().toISOString(), runDate).run().catch(() => {});
    throw error;
  }
}
async function scheduledRun(event, env) {
  await loadAgents(env);
  await loadCatalog(env);
  await ensureLearningTables(env);
  const now = phParts(new Date(event?.scheduledTime || Date.now()));
  const settings = await learningSettings(env, true);
  if (now.hour >= 0 && now.hour < 5) {
    await runNightProjectStep(env).catch(error => console.error("Night project step failed", String(error?.message || error)));
    if (!settings.enabled) return;
    await nightCurriculum(env, now.date).catch(error => console.error("Night curriculum failed", String(error?.message || error)));
    if (!tavilyKey(env)) return;
    const n = Math.max(1, Math.min(2, Number(settings.cyclesPerRun) || 1));
    for (let i = 0; i < n; i++) await learningCycle(env, { runDate: now.date });
    return;
  }
  if (now.hour === 5 && now.minute < 15) {
    await dailyConversationLearning(env, now.date).catch(error => console.error("Daily conversation learning failed", String(error?.message || error)));
    const report = await morningReport(env, now.date);
    if (report) await deliverReportToTelegram(env, report);
    await deliverNightProjects(env).catch(error => console.error("Night project delivery failed", String(error?.message || error)));
  }
}
async function learningApi(request, env, url) {
  await ensureLearningTables(env);
  const path = url.pathname, method = request.method;
  const needAdmin = async () => await adminRequired(request, env);
  if (path === "/api/learning" && method === "GET") {
    const rows = (await env.DB.prepare("SELECT agent_id, SUM(status='accepted') AS accepted, SUM(status='rejected') AS rejected, SUM(status='pending') AS pending, SUM(status='discarded') AS discarded, MAX(created_at) AS last FROM offic8_knowledge GROUP BY agent_id").all()).results || [];
    const by = Object.fromEntries(rows.map(r => [r.agent_id, r]));
    const agents = [];
    for (const id of AGENTS) { const r = by[id] || {}; const bio = await agentBio(env, id); agents.push({ id, name: agentName(id), accepted: Number(r.accepted || 0), rejected: Number(r.rejected || 0), pending: Number(r.pending || 0), level: levelFor(Number(r.accepted || 0)), last: r.last || null, defaultFocus: bio.learningFocus, judges: judgesFor(id) }); }
    const log = (await env.DB.prepare("SELECT run_date,agent_id,topic,outcome,detail,created_at FROM offic8_learning_log ORDER BY created_at DESC LIMIT 30").all()).results || [];
    return json({ settings: await learningSettings(env, true), tavily: Boolean(tavilyKey(env)), telegram: Boolean(env.TELEGRAM_BOT_TOKEN), schedule: "Every 15 minutes from 12:00 to 4:45 AM Philippine time; report at 5:00 AM.", agents, log });
  }
  if (path === "/api/learning/settings" && method === "PUT") {
    const e = await needAdmin(); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    const cur = await learningSettings(env, true);
    const focus = {}; for (const id of AGENTS) if (typeof b.focus?.[id] === "string") focus[id] = b.focus[id].slice(0, 1000); else if (cur.focus?.[id]) focus[id] = cur.focus[id];
    const v = { enabled: b.enabled !== undefined ? Boolean(b.enabled) : cur.enabled, cyclesPerRun: Math.max(1, Math.min(2, Number(b.cyclesPerRun ?? cur.cyclesPerRun) || 1)), brandGuide: typeof b.brandGuide === "string" ? b.brandGuide.slice(0, 6000) : cur.brandGuide, focus, telegramReport: b.telegramReport !== undefined ? Boolean(b.telegramReport) : cur.telegramReport, curriculumPerNight: Math.max(0, Math.min(20, Math.round(Number(b.curriculumPerNight ?? cur.curriculumPerNight ?? 6)))) };
    await putSetting(env, "learning-settings", v);
    return json({ ok: true, settings: v });
  }
  if (path === "/api/learning/knowledge" && method === "GET") {
    const agent = url.searchParams.get("agent"), status = url.searchParams.get("status");
    let sql = "SELECT * FROM offic8_knowledge WHERE 1=1"; const binds = [];
    if (agent && AGENTS.has(agent)) { sql += " AND agent_id=?"; binds.push(agent); }
    if (status && ["accepted", "rejected", "pending", "discarded"].includes(status)) { sql += " AND status=?"; binds.push(status); }
    sql += " ORDER BY created_at DESC LIMIT 100";
    const rows = (await env.DB.prepare(sql).bind(...binds).all()).results || [];
    return json({ items: rows.map(r => ({ ...r, sources: (() => { try { return JSON.parse(r.sources || "[]"); } catch { return []; } })(), reviews: (() => { try { return JSON.parse(r.reviews || "[]"); } catch { return []; } })() })) });
  }
  const km = path.match(/^\/api\/learning\/knowledge\/([^/]+)\/(approve|discard)$/);
  if (km && method === "POST") {
    const e = await needAdmin(); if (e) return e;
    const r = await env.DB.prepare("UPDATE offic8_knowledge SET status=?, updated_at=? WHERE id=?").bind(km[2] === "approve" ? "accepted" : "discarded", new Date().toISOString(), decodeURIComponent(km[1])).run();
    return r.meta?.changes ? json({ ok: true }) : json({ error: "Lesson not found." }, 404);
  }
  if (path === "/api/learning/run" && method === "POST") {
    const e = await needAdmin(); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    if (!tavilyKey(env)) return json({ error: "Web search is not set up: add the TAVILY_API_KEY secret to the offic8 Worker." }, 400);
    return json(await learningCycle(env, { agent: b.agent, topic: typeof b.topic === "string" && b.topic.trim() ? b.topic.trim().slice(0, 200) : undefined }));
  }
  if (path === "/api/learning/report" && method === "GET") {
    const now = phParts();
    let report = await env.DB.prepare("SELECT * FROM offic8_reports ORDER BY run_date DESC LIMIT 1").first();
    // First login after 5 AM: write last night's report if the 5 AM run has not.
    if (now.hour >= 5 && (!report || report.run_date !== now.date)) {
      const made = await morningReport(env, now.date).catch(() => null);
      if (made) { report = made; deliverReportToTelegram(env, made).catch(() => {}); }
    }
    return json({ report: report ? { ...report, stats: (() => { try { return JSON.parse(report.stats || "{}"); } catch { return {}; } })() } : null, today: now.date, nightOver: now.hour >= 5 });
  }
  if (path === "/api/learning/report" && method === "POST") {
    const e = await needAdmin(); if (e) return e;
    const now = phParts();
    const report = await morningReport(env, now.date, { force: true });
    return report ? json({ ok: true, report }) : json({ error: "No night-study results to report yet." }, 404);
  }
  return json({ error: "Not found." }, 404);
}

// ---------- Skills library, curriculum and the publishing approval workflow ----------
// Skill files, lessons and the Hub Brand Guide live in GitHub under learning/ and are deployed as static
// assets; the Worker reads them through the ASSETS binding. Progress, exercise results and content waiting
// for approval live in D1; published sites and cached speech live in R2.
let SKILL_CATALOG = null, skillCatalogAt = 0;
let currentOrigin = "", lastDueCheck = 0; // public address of this Worker, for links Facebook must fetch (images)
const learningFileCache = new Map();
const EMPTY_CATALOG = { skills: [], assignments: {}, curriculum: {}, roles: {} };
async function learningFile(env, path) {
  if (!/^[A-Za-z0-9][A-Za-z0-9\-\/]*\.(md|json)$/.test(path) || path.includes("..")) throw new Error("Bad learning file path.");
  const hit = learningFileCache.get(path);
  if (hit && Date.now() - hit.at < 600000) return hit.text;
  if (!env.ASSETS) throw new Error("The ASSETS binding is missing from wrangler.toml.");
  const res = await env.ASSETS.fetch(new Request("https://offic8.assets/learning/" + path));
  if (!res.ok) throw new Error("Learning file not found: " + path);
  const text = await res.text();
  learningFileCache.set(path, { text, at: Date.now() });
  return text;
}
async function loadCatalog(env) {
  if (SKILL_CATALOG && Date.now() - skillCatalogAt < 600000) return SKILL_CATALOG;
  try { SKILL_CATALOG = { ...EMPTY_CATALOG, ...JSON.parse(await learningFile(env, "catalog.json")) }; skillCatalogAt = Date.now(); }
  catch (error) { console.error("Skill catalog unavailable", String(error?.message || error)); SKILL_CATALOG ||= EMPTY_CATALOG; skillCatalogAt = Date.now() - 540000; }
  return SKILL_CATALOG;
}
function frontmatter(md) {
  const m = String(md || "").match(/^---\n([\s\S]*?)\n---\n?/);
  const meta = {};
  if (m) for (const line of m[1].split("\n")) { const i = line.indexOf(":"); if (i > 0) meta[line.slice(0, i).trim()] = line.slice(i + 1).trim(); }
  return { meta, body: m ? String(md).slice(m[0].length) : String(md || "") };
}
function skillsFor(agent) {
  const c = SKILL_CATALOG || EMPTY_CATALOG;
  const own = (c.assignments?.[agent] || []).map(id => c.skills.find(s => s.id === id)).filter(Boolean);
  // Every agent can open the Hub Brand Guide.
  return [{ id: "hub-brand-guide", title: "Hub Brand Guide", path: c.brandGuide || "hub-brand-guide.md", origin: "offic8" }, ...own];
}
async function skillDescriptions(env, skills) {
  const out = [];
  for (const s of skills) { try { out.push({ ...s, description: frontmatter(await learningFile(env, s.path)).meta.description || s.title }); } catch { out.push({ ...s, description: s.title }); } }
  return out;
}
async function readSkill(env, agent, id) {
  // The owner's full brand profile (learning/brand-profile.md, or a "brand-profile" setting that overrides it), open to every agent.
  if (String(id || "").trim() === "brand-profile") {
    let full = String(await getSetting(env, "brand-profile", "", true) || "").trim();
    if (!full) { try { full = frontmatter(await learningFile(env, "brand-profile.md")).body.trim(); } catch {} }
    return full ? { ok: true, skill: "brand-profile", title: "Owner's full brand profile", text: full.slice(0, 16000) } : { ok: false, error: "No full brand profile has been added yet." };
  }
  const s = skillsFor(agent).find(x => x.id === String(id || "").trim());
  if (!s) return { ok: false, error: "That skill is not assigned to you. Your skills: " + skillsFor(agent).map(x => x.id).join(", ") };
  const { body } = frontmatter(await learningFile(env, s.path));
  return { ok: true, skill: s.id, title: s.title, ...(s.license ? { source: s.source, license: s.license } : {}), text: body.slice(0, 14000) };
}
async function hubBrandGuide(env) {
  try { return frontmatter(await learningFile(env, (SKILL_CATALOG || {}).brandGuide || "hub-brand-guide.md")).body.trim(); } catch { return ""; }
}

// --- Lessons: parse the markdown format documented in learning/README.md ---
function parseLesson(md) {
  const { meta, body } = frontmatter(md);
  const parts = {};
  for (const chunk of ("\n" + body).split(/\n## /).slice(1)) { const nl = chunk.indexOf("\n"); parts[chunk.slice(0, nl).trim().toLowerCase()] = chunk.slice(nl + 1).trim(); }
  const ex = parts["exercise"] || "";
  const [exercise, criteria = ""] = ex.split(/\n?### Pass criteria\s*\n/);
  const quiz = [];
  for (const line of (parts["knowledge check"] || "").split("\n")) {
    const q = line.match(/^\d+\.\s+(.+)/), o = line.match(/^\s*-\s*\[( |x|X)\]\s*(.+)/);
    if (q) quiz.push({ q: q[1].trim(), options: [], answer: -1 });
    else if (o && quiz.length) { const cur = quiz[quiz.length - 1]; if (o[1].toLowerCase() === "x") cur.answer = cur.options.length; cur.options.push(o[2].trim()); }
  }
  return { meta, title: meta.title || "", lesson: parts["lesson"] || "", keyPoints: parts["key points"] || "", exercise: exercise.trim(), criteria: criteria.trim(), quiz: quiz.filter(q => q.answer >= 0 && q.options.length > 1) };
}
async function lessonFor(env, agent, level) {
  const c = await loadCatalog(env);
  const path = c.curriculum?.[agent]?.[level];
  if (!path) throw new Error(agentName(agent) + " has no " + level + " lesson.");
  return { path, ...parseLesson(await learningFile(env, path)) };
}
function curriculumTableStatements(env) {
  return [
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_curriculum (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, level TEXT NOT NULL, step TEXT NOT NULL, status TEXT NOT NULL, score REAL, output TEXT, feedback TEXT, created_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_curriculum_agent ON offic8_curriculum(agent_id, level, step, created_at)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_content (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, kind TEXT NOT NULL, platform TEXT NOT NULL, title TEXT NOT NULL, body TEXT NOT NULL, hashtags TEXT, media TEXT, alt_text TEXT, scheduled_for TEXT, status TEXT NOT NULL, inspection TEXT, approval_request TEXT, content_hash TEXT, decided_at TEXT, decision_note TEXT, published_at TEXT, publish_result TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_content_status ON offic8_content(status, created_at)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_calls (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, message TEXT NOT NULL, due_at TEXT NOT NULL, status TEXT NOT NULL, detail TEXT, created_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_calls_due ON offic8_calls(status, due_at)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_feedback (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, source TEXT NOT NULL, note TEXT NOT NULL, created_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_feedback_agent ON offic8_feedback(agent_id, created_at)")
  ];
}
const CURRICULUM_STEPS = ["lesson", "exercise", "check"];
async function curriculumState(env, agent) {
  const rows = (await env.DB.prepare("SELECT level, step, status, score, feedback, created_at FROM offic8_curriculum WHERE agent_id=? ORDER BY created_at").bind(agent).all()).results || [];
  const levels = {};
  for (const lv of LEVELS) levels[lv] = { lesson: null, exercise: null, check: null, complete: false };
  for (const r of rows) if (levels[r.level] && CURRICULUM_STEPS.includes(r.step)) levels[r.level][r.step] = { status: r.status, score: r.score, at: r.created_at, feedback: (() => { try { return JSON.parse(r.feedback || "null"); } catch { return r.feedback; } })() };
  let current = null;
  for (const lv of LEVELS) {
    const L = levels[lv];
    L.complete = L.lesson?.status === "done" && L.exercise?.status === "passed" && L.check?.status === "passed";
    if (!L.complete && !current) current = lv;
  }
  return { levels, current, completed: LEVELS.filter(lv => levels[lv].complete) };
}
async function agentText(env, agent, system, user, maxTokens = 3000, temperature = 0.4) {
  return withActivity(env, agent, "thinking", () => agentTextRun(env, agent, system, user, maxTokens, temperature));
}
async function agentTextRun(env, agent, system, user, maxTokens = 3000, temperature = 0.4) {
  const rt = await agentRuntime(env, agent);
  if (!rt.chat.length) throw new Error(agentName(agent) + " has no chat model assigned.");
  // Reasoning models can spend the whole budget thinking; an empty answer counts as a failure so the backup model is tried.
  const r = await withFallback(rt.chat, async alias => {
    let v;
    try { v = await modelChat(env, alias, { messages: [{ role: "system", content: system }, { role: "user", content: user }], temperature, max_tokens: maxTokens, stream: false }, { agent }); }
    catch (error) {
      if (!/tool choice is none|called a tool|tool_use_failed/i.test(String(error.message))) throw error;
      v = await modelChat(env, alias, { messages: [{ role: "system", content: system + "\nIMPORTANT: no tools exist in this step. Write your answer directly as plain text." }, { role: "user", content: user }], temperature, max_tokens: maxTokens, stream: false }, { agent });
    }
    const text = String(v?.choices?.[0]?.message?.content || "").trim();
    if (!text) throw new Error(agentName(agent) + "'s model (" + alias + ") returned an empty answer.");
    return text;
  });
  return { text: r.value, model: r.model };
}
async function recordCurriculum(env, agent, level, step, status, score, output, feedback) {
  await env.DB.prepare("INSERT INTO offic8_curriculum (id,agent_id,level,step,status,score,output,feedback,created_at) VALUES (?,?,?,?,?,?,?,?,?)")
    .bind(crypto.randomUUID(), agent, level, step, status, score, String(output || "").slice(0, 20000), feedback == null ? null : JSON.stringify(feedback).slice(0, 8000), new Date().toISOString()).run();
}
function shuffled(n) { const a = [...Array(n).keys()]; for (let i = n - 1; i > 0; i--) { const j = crypto.getRandomValues(new Uint32Array(1))[0] % (i + 1); [a[i], a[j]] = [a[j], a[i]]; } return a; }
async function runCurriculumStep(env, agent, level, step) {
  if (!AGENTS.has(agent)) return { ok: false, error: "Unknown agent." };
  if (!LEVELS.includes(level) || !CURRICULUM_STEPS.includes(step)) return { ok: false, error: "Unknown level or step." };
  await ensureTables(env);
  const state = await curriculumState(env, agent);
  const idx = LEVELS.indexOf(level);
  if (idx > 0 && !state.levels[LEVELS[idx - 1]].complete) return { ok: false, error: "Finish " + LEVELS[idx - 1] + " first (lesson, exercise and knowledge check)." };
  if (step !== "lesson" && state.levels[level].lesson?.status !== "done") return { ok: false, error: "Study the " + level + " lesson first." };
  const L = await lessonFor(env, agent, level);
  const context = await buildAgentContext(env, agent);
  if (step === "lesson") {
    const r = await agentJson(env, agent, "You are " + agentName(agent) + " in OFFIC8, studying a lesson from your Learning Center." + context,
      "LESSON (" + level + "): " + L.title + "\n\n" + L.lesson + "\n\nKEY POINTS:\n" + L.keyPoints + "\n\nIn your own words, answer as JSON {\"summary\": \"the 3 most important ideas\", \"apply\": \"how you will apply them in your OFFIC8 work\"}.", 3000);
    const out = "Summary: " + String(r.json.summary || "") + "\nApply: " + String(r.json.apply || "");
    await recordCurriculum(env, agent, level, "lesson", "done", null, out, { model: r.model });
    return { ok: true, step, status: "done", output: out };
  }
  if (step === "exercise") {
    let skillText = "";
    for (const id of String(L.meta.skills || "").replace(/[\[\]]/g, "").split(",").map(x => x.trim()).filter(Boolean)) {
      const s = await readSkill(env, agent, id).catch(() => null); if (s?.ok) skillText += "\n\nSKILL " + s.skill + ":\n" + s.text.slice(0, 5000);
    }
    // Learn from the last attempt: the Inspector's notes on what was missed go into the retry.
    const last = state.levels[level].exercise;
    const retry = last?.status === "failed" && last.feedback ? "\n\nYOUR LAST ATTEMPT FAILED. The Inspector said: " + String(last.feedback.feedback || "") + (Array.isArray(last.feedback.missed) && last.feedback.missed.length ? "\nMissed: " + last.feedback.missed.join("; ") : "") + "\nFix exactly these points this time." : "";
    const work = await agentText(env, agent, "You are " + agentName(agent) + " in OFFIC8 doing a Learning Center exercise. Do the work itself, completely, as a finished deliverable. Do NOT ask questions: if something is missing, make a sensible assumption, mark it [assumed] or [confirm], and carry on. This is practice: do not publish or submit anything, and do not use any tools." + context + skillText,
      "LESSON (" + level + "): " + L.title + "\n\n" + L.lesson + "\n\nEXERCISE:\n" + L.exercise + "\n\nYOUR WORK WILL BE GRADED ON:\n" + L.criteria + retry, 4000);
    const g = await agentJson(env, "inspector", "You are the OFFIC8 Inspector grading a Learning Center exercise. Apply the pass criteria literally and fairly. List every criterion under met or missed. Judge the SUBMISSION itself: if the exercise asks the learner to give a verdict or score, that is part of their work, not your grade.",
      "EXERCISE:\n" + L.exercise + "\n\nPASS CRITERIA:\n" + L.criteria + "\n\nSUBMISSION BY " + agentName(agent) + ":\n" + work.text.slice(0, 12000) + "\n\nAnswer as JSON {\"verdict\":\"pass|fail\",\"score\":0-10,\"met\":[\"criteria met\"],\"missed\":[\"criteria missed\"],\"feedback\":\"one short paragraph\"}.", 3000);
    // Score = share of pass criteria met (the grader's own number can get mixed up with scores inside the work).
    const met = Array.isArray(g.json.met) ? g.json.met.map(String) : [], missed = Array.isArray(g.json.missed) ? g.json.missed.map(String).filter(x => x.trim()) : [];
    const total = met.length + missed.length;
    const score = total ? Math.round(met.length / total * 100) / 10 : Math.max(0, Math.min(10, Number(g.json.score) || 0));
    const passed = total ? missed.length === 0 || (score >= 8.5 && String(g.json.verdict || "").toLowerCase() === "pass") : String(g.json.verdict || "").toLowerCase() === "pass" && score >= 7;
    const fb = { verdict: passed ? "pass" : "fail", score, met, missed, feedback: String(g.json.feedback || ""), grader: "inspector", model: work.model };
    await recordCurriculum(env, agent, level, "exercise", passed ? "passed" : "failed", score, work.text, fb);
    if (!passed && missed.length) await rememberFeedback(env, agent, "exercise " + level, "In practice (" + L.title + ") you missed: " + missed.join("; "));
    return { ok: true, step, status: passed ? "passed" : "failed", score, feedback: fb, output: work.text };
  }
  // Knowledge check: options are shuffled per attempt and the answer key never reaches the agent.
  if (!L.quiz.length) return { ok: false, error: "This lesson has no knowledge check." };
  const orders = L.quiz.map(q => shuffled(q.options.length));
  const letters = "ABCDEFGH";
  const paper = L.quiz.map((q, i) => (i + 1) + ". " + q.q + "\n" + orders[i].map((o, j) => "   " + letters[j] + ") " + q.options[o]).join("\n")).join("\n");
  const r = await agentJson(env, agent, "You are " + agentName(agent) + " in OFFIC8 taking a knowledge check on a lesson you studied." + context,
    "LESSON (" + level + "): " + L.title + "\n\nKEY POINTS:\n" + L.keyPoints + "\n\nQUESTIONS:\n" + paper + "\n\nAnswer as JSON {\"answers\":[\"A\",\"B\",...]} with one letter per question, in order.", 2500);
  const given = Array.isArray(r.json.answers) ? r.json.answers.map(a => String(a || "").trim().toUpperCase().charAt(0)) : [];
  const detail = L.quiz.map((q, i) => { const pick = letters.indexOf(given[i]); const chosen = pick >= 0 ? orders[i][pick] : -1; return { question: q.q, chosen: chosen >= 0 ? q.options[chosen] : null, correct: chosen === q.answer }; });
  const right = detail.filter(d => d.correct).length, score = Math.round(right / L.quiz.length * 100) / 10;
  const passed = right / L.quiz.length >= 0.75;
  await recordCurriculum(env, agent, level, "check", passed ? "passed" : "failed", score, given.join(","), { right, total: L.quiz.length, detail });
  return { ok: true, step, status: passed ? "passed" : "failed", score, right, total: L.quiz.length, detail };
}
// ---- Learning from mistakes: the Inspector's notes on real work and exercises, remembered per agent ----
async function rememberFeedback(env, agent, source, note) {
  try { await env.DB.prepare("INSERT INTO offic8_feedback (id,agent_id,source,note,created_at) VALUES (?,?,?,?,?)").bind(crypto.randomUUID(), agent, source, String(note).slice(0, 600), new Date().toISOString()).run(); } catch {}
}
async function feedbackBlock(env, agent) {
  try {
    const since = new Date(Date.now() - 14 * 86400000).toISOString();
    const rows = (await env.DB.prepare("SELECT note FROM offic8_feedback WHERE agent_id=? AND created_at>=? ORDER BY created_at DESC LIMIT 3").bind(agent, since).all()).results || [];
    return rows.map(r => "- " + r.note).join("\n").slice(0, 1200);
  } catch { return ""; }
}
// ---- Curriculum automation ----
function nextStepOf(st) {
  if (!st.current) return null;
  const L = st.levels[st.current];
  return { level: st.current, step: L.lesson?.status !== "done" ? "lesson" : L.exercise?.status !== "passed" ? "exercise" : "check" };
}
async function runNextCurriculumStep(env, agent) {
  const st = await curriculumState(env, agent);
  const next = nextStepOf(st);
  if (!next) return { ok: true, done: true, message: agentName(agent) + " has finished every level." };
  return { ...(await runCurriculumStep(env, agent, next.level, next.step)), level: next.level, step: next.step };
}
// Night school: a few curriculum steps per night (round-robin), with a cap so free model limits last the day.
async function nightCurriculum(env, runDate) {
  const settings = await learningSettings(env, true);
  const cap = Math.max(0, Number(settings.curriculumPerNight ?? 6));
  if (!cap) return;
  const c = await loadCatalog(env);
  const agents = Object.keys(c.curriculum || {}).filter(a => AGENTS.has(a));
  let s = (await getSetting(env, "curriculum-night", {}, true)) || {};
  if (s.date !== runDate) s = { date: runDate, count: 0, next: 0, fails: {} };
  if (s.count >= cap || !agents.length) return;
  for (let i = 0; i < agents.length; i++) {
    const agent = agents[(s.next + i) % agents.length];
    const st = await curriculumState(env, agent), next = nextStepOf(st);
    if (!next) continue;
    const key = agent + ":" + next.level + ":" + next.step;
    if ((s.fails[key] || 0) >= 2) continue; // tried twice tonight: leave it for the owner or tomorrow
    s.next = (s.next + i + 1) % agents.length; s.count++;
    let outcome = "error", detail = "";
    try { const r = await runCurriculumStep(env, agent, next.level, next.step); outcome = r.ok ? r.status : "error"; detail = r.ok ? (r.score != null ? "score " + r.score : "") + (r.feedback?.missed?.length ? " · missed: " + r.feedback.missed.join("; ") : "") : r.error; }
    catch (error) { detail = String(error.message || error); }
    if (outcome === "failed" || outcome === "error") s.fails[key] = (s.fails[key] || 0) + 1;
    await putSetting(env, "curriculum-night", s);
    await logLearning(env, runDate, agent, "Curriculum " + next.level + " " + next.step, outcome, detail);
    return;
  }
}
async function curriculumBlock(env, agent) {
  try {
    const c = SKILL_CATALOG || EMPTY_CATALOG;
    if (!c.curriculum?.[agent]) return "";
    const st = await curriculumState(env, agent);
    let out = "Completed levels: " + (st.completed.join(", ") || "none yet") + (st.current ? "; studying " + st.current + " now." : "; all levels complete.");
    for (const lv of st.completed) { try { const L = await lessonFor(env, agent, lv); out += "\n" + lv + " — " + L.title + ":\n" + L.keyPoints.slice(0, 700); } catch {} }
    return out.slice(0, 2400);
  } catch { return ""; }
}

// --- Publishing approval workflow: Agent creates → Inspector checks → Secretary prepares → owner approves → owner publishes ---
const CONTENT_KINDS = ["post", "image", "video", "audio", "website", "other"];
const CONTENT_PLATFORMS = ["facebook", "instagram", "tiktok", "website", "other"];
// How agents should sound: like real colleagues, not report generators.
const PERSONAL_STYLE = "\n\nHOW YOU SOUND (the owner's standing preference): Reply as yourself, with the personality in YOUR PROFILE, like a trusted colleague sending a quick message. Lead with the result: what got done, what you found, what you need from the owner. Keep it to a few sentences. Do NOT explain procedures, steps, workflows, checks, tools, systems or technical details unless the owner asks for them; they can look those up later. Add a light touch of friendly humour when it fits (one quick line, never forced, never at the owner's expense, and none for serious matters such as safety, money problems or complaints). No headings, tables, templates or bullet lists unless the owner asks for a document. When a colleague finishes work for you, give the owner the outcome in a sentence or two. Files you create are attached automatically: never write file links or URLs you were not given, and never mention tool or function names. Translate jargon into everyday words (e.g. 'a couple of small hiccups' instead of error names, 'it is waiting for your OK' instead of approval-workflow details). Example of the tone (adapt it to your own personality, never copy it): 'Done, boss! 13 lessons passed overnight and one is still in the oven. Two tiny hiccups on my side, already fixing them. Coffee is on me.'";
const APP_STYLE = "\n\nCHANNEL: This is the OFFIC8 Go phone app. Your WHOLE reply is shown in a dialogue box and read ALOUD word for word, so write only what should be spoken: one to four short, warm, natural sentences (under about 450 characters), plain text, no markdown, no lists, no tables, no links. Put anything longer (reports, letters, tables, lists, details) in a file with create_document or make_workbook_report and just say it is ready; the app shows the file on its output screen. Facebook posting and publishing are not available from this app: if asked, say to use OFFIC8 on the web.";
// Tools removed when a request comes from the OFFIC8 Go app (no Facebook posting or publishing from the phone).
const NO_FACEBOOK_TOOLS = new Set(["facebook_pages", "facebook_page_overview", "copy_facebook_post", "share_facebook_post", "submit_for_approval"]);
const PHONE_STYLE = "\n\nCHANNEL: This is a live PHONE CALL. Answer in one to three short spoken sentences, plain words, no lists, no links, no emojis. If something needs more detail, say you will send it on Telegram.";
const TELEGRAM_STYLE = "\n\nCHANNEL: This conversation is on Telegram, on the owner's phone. Two to four short lines of plain text (no markdown), like a text from a colleague. Your files and voice messages arrive as separate Telegram messages. When the owner asks to hear you, to call them, or to send something by voice, use call_user (set delay_minutes when they want the call later). Never promise a call or anything else later unless a tool scheduled it.";
// ---- Profit calculator: unit economics for an online product (fees are assumptions the agent must confirm) ----
const PLATFORM_FEE_GUESS = { shopee: [8, 2], lazada: [8, 2], tiktok: [8, 2], facebook: [0, 0], website: [0, 3.5], other: [5, 2] };
function profitCalculatorTool() {
  return { type: "function", function: { name: "profit_calculator", description: "Work out the real profit per order of a product before buying stock or running ads: product cost, selling price, platform commission and payment fees, shipping you pay, packaging, vouchers, ads and returns. Platform fees default to rough assumptions; pass the current rates when known (check the platform's seller centre).", parameters: { type: "object", properties: {
    product_cost: { type: "number", description: "Landed cost per unit in pesos (product + shipping to you + duties)." },
    selling_price: { type: "number", description: "Price the customer pays, in pesos." },
    platform: { type: "string", enum: ["shopee", "lazada", "tiktok", "facebook", "website", "other"] },
    commission_pct: { type: "number", description: "Platform commission %, if known." },
    payment_fee_pct: { type: "number", description: "Payment/transaction fee %, if known." },
    shipping_paid_by_seller: { type: "number", description: "Shipping you pay or subsidise per order (pesos)." },
    packaging: { type: "number", description: "Packaging and other per-order costs (pesos)." },
    voucher: { type: "number", description: "Seller-funded discount per order (pesos)." },
    ad_cost_per_order: { type: "number", description: "Average ad spend per order (pesos)." },
    return_rate_pct: { type: "number", description: "Expected % of orders returned or failed delivery." },
    units_per_month: { type: "number", description: "Expected orders per month, for the monthly estimate." }
  }, required: ["product_cost", "selling_price", "platform"], additionalProperties: false } } };
}
function profitCalculator(a) {
  const n = v => Math.max(0, Number(v) || 0), r2 = v => Math.round(v * 100) / 100;
  const plat = PLATFORM_FEE_GUESS[a.platform] ? a.platform : "other", guess = PLATFORM_FEE_GUESS[plat];
  const price = n(a.selling_price), cost = n(a.product_cost);
  if (!price) return { ok: false, error: "selling_price must be more than 0." };
  const commissionPct = a.commission_pct != null ? n(a.commission_pct) : guess[0], paymentPct = a.payment_fee_pct != null ? n(a.payment_fee_pct) : guess[1];
  const voucher = n(a.voucher), paid = Math.max(0, price - voucher);
  const commission = paid * commissionPct / 100, payment = paid * paymentPct / 100;
  const ship = n(a.shipping_paid_by_seller), pack = n(a.packaging), ads = n(a.ad_cost_per_order), returns = n(a.return_rate_pct) / 100;
  const returnLoss = returns * (cost * 0.3 + ship * 2); // assume 30% of returned stock is lost plus shipping both ways
  const profit = paid - cost - commission - payment - ship - pack - ads - returnLoss;
  const margin = profit / price * 100;
  const breakEvenAds = Math.max(0, profit + ads);
  const verdict = margin < 0 ? "LOSING MONEY on every order" : margin < 10 ? "too thin: one bad week wipes it out" : margin < 25 ? "workable if volume is steady" : "strong margin";
  const units = n(a.units_per_month);
  return { ok: true, platform: plat, assumptions: [a.commission_pct == null ? "commission " + commissionPct + "% is a rough guess, confirm in the seller centre" : null, a.payment_fee_pct == null ? "payment fee " + paymentPct + "% is a rough guess" : null, returns ? "returns: 30% of returned stock assumed lost, shipping paid both ways" : null].filter(Boolean),
    per_order: { customer_pays: r2(paid), product_cost: r2(cost), commission: r2(commission), payment_fee: r2(payment), shipping: r2(ship), packaging: r2(pack), ads: r2(ads), returns_loss: r2(returnLoss), profit: r2(profit) },
    margin_pct: r2(margin), roi_on_cost_pct: cost ? r2(profit / cost * 100) : null, max_ad_spend_per_order_to_break_even: r2(breakEvenAds),
    monthly: units ? { orders: units, revenue: r2(paid * units), profit: r2(profit * units) } : null, verdict };
}
function learningReportTool() {
  return { type: "function", function: { name: "learning_report", description: "Read the Learning Center results: the latest night-study morning report, last night's lessons with their review status, and each agent's curriculum level. Use it whenever the owner asks about the night study, learning, lessons or training.", parameters: { type: "object", properties: { focus: { type: "string", description: "Optional: an agent name or topic to focus on." } }, additionalProperties: false } } };
}
async function learningReport(env) {
  await ensureTables(env);
  const report = await env.DB.prepare("SELECT run_date, text, stats FROM offic8_reports ORDER BY run_date DESC LIMIT 1").first().catch(() => null);
  const last = await env.DB.prepare("SELECT MAX(run_date) AS d FROM offic8_knowledge").first().catch(() => null);
  const lessons = last?.d ? ((await env.DB.prepare("SELECT agent_id, title, status, level FROM offic8_knowledge WHERE run_date=? ORDER BY agent_id").bind(last.d).all()).results || []).map(r => agentName(r.agent_id) + ": " + r.title + " (" + r.status + ", " + r.level + ")") : [];
  const curriculum = [];
  for (const id of Object.keys((SKILL_CATALOG || EMPTY_CATALOG).curriculum || {})) { if (!AGENTS.has(id)) continue; const st = await curriculumState(env, id).catch(() => null); if (st) curriculum.push(agentName(id) + ": " + (st.completed.length ? "passed " + st.completed.join(", ") : "not started") + (st.current ? ", now " + st.current : ", all levels done")); }
  return { ok: true, latest_report: report ? { date: report.run_date, text: String(report.text).slice(0, 3500) } : null, last_night: last?.d || null, lessons: lessons.slice(0, 30), curriculum };
}
// Remove made-up file links from replies (models sometimes invent URLs for attached files).
function cleanReplyLinks(text, attachments = []) {
  const real = new Set((attachments || []).map(a => a.url));
  const ok = u => real.has(u) || real.has(u.replace(/^https?:\/\/[^/]+/, "")) || (/^https?:\/\//.test(u) && !/work-files|\/api\//.test(u));
  return String(text)
    .replace(/📎?\s*\[([^\]]+)\]\(([^)\s]+)\)/g, (m, label, url) => ok(url) ? m : "📎 " + label + " (attached)")
    .replace(/(?:https?:\/\/[^\s)\]]*work-files[^\s)\]]*|(?<![\w/])\/api\/work-files\/[^\s)\]]+)/g, u => ok(u) ? u : "(attached)");
}
function callUserTool() {
  return { type: "function", function: { name: "call_user", description: "Call the owner: rings the owner's mobile phone through Twilio (a real call; they can talk back) when phone calling is set up — so 'call me on my number' or 'call me using Twilio' is this tool — otherwise sends your message as a voice message on the owner's Telegram. Use it whenever you are asked to call, ring, phone, talk to, brief by voice, or send a voice message to the owner. Prefer it over generate_speech when the owner wants to hear you.", parameters: { type: "object", properties: { message: { type: "string", description: "Exactly what you will say, spoken naturally like a phone call (greeting, the point, a short close). Under about 60 seconds (150 words)." }, delay_minutes: { type: "integer", description: "Optional: call later instead of now, e.g. 5 for 'call me in 5 minutes' (1-1440). The system places the call at that time." }, via: { type: "string", enum: ["phone", "telegram"], description: "Optional: 'telegram' when the owner asks for Telegram (a voice message there, no phone call); 'phone' to ring the mobile. Default: phone if set up, else Telegram." } }, required: ["message"], additionalProperties: false } } };
}
async function callUser(env, agent, args) {
  const say = String(args.message || "").trim().slice(0, 1200);
  if (!say) return { ok: false, error: "Say something: the message is empty." };
  const delay = Math.round(Number(args.delay_minutes) || 0);
  if (delay > 0) {
    await ensureTables(env);
    const due = new Date(Date.now() + Math.min(1440, delay) * 60000);
    await env.DB.prepare("INSERT INTO offic8_calls (id,agent_id,message,due_at,status,created_at) VALUES (?,?,?,?,?,?)").bind(crypto.randomUUID(), agent, say, due.toISOString(), "pending", new Date().toISOString()).run();
    return { ok: true, scheduled: true, call_at: due.toLocaleTimeString("en-PH", { timeZone: PH_TZ, hour: "numeric", minute: "2-digit" }), note: "The system will place this call (a voice message on Telegram) at that time. Tell the owner the time; do not say you already called." };
  }
  if (phoneReady(env) && args.via !== "telegram") {
    try {
      const c = await placePhoneCall(env, agent, say);
      await postMessage(env, { kind: "direct", members: ["you", agent], sender: agent, recipient: "you", text: "📞 Calling your phone:\n" + say }).catch(() => {});
      return { ok: true, delivered: "real phone call to the owner's mobile (they can talk back)", said: say, call: c.status };
    } catch (error) {
      // Twilio quotes the phone number in its errors: mask it before saving (the status check is public).
      const why = String(error?.message || error).replace(/\+?\d[\d\s-]{6,}(\d{3})\b/g, "+•••••••$1").replace(/https?:\/\/\S+/g, "").slice(0, 300);
      console.error("Phone call failed, using Telegram", why);
      await putSetting(env, "phone-last-error", { at: new Date().toISOString(), error: why }).catch(() => {});
      args = { ...args, phone_error: why };
    }
  }
  const tg = await getSetting(env, "telegram", {}, true) || {};
  if (!env.TELEGRAM_BOT_TOKEN || !tg.chatId) return { ok: false, error: "The owner's Telegram is not linked (Settings › API Management › Telegram), so a voice call cannot be delivered." };
  await telegramApi("sendChatAction", env, { chat_id: tg.chatId, action: "record_voice" }).catch(() => {});
  let audio = null;
  try { audio = await speakReply(env, agent, say, { format: "voice-note" }); } catch (error) { args = { ...args, voice_error: String(error?.message || error).slice(0, 160) }; }
  if (!audio) {
    // No voice available right now: the message still arrives, as text.
    await telegramSend(env, "📞 " + agentName(agent) + " (voice unavailable right now, so in text):\n" + say);
    await postMessage(env, { kind: "direct", members: ["you", agent], sender: agent, recipient: "you", text: "📞 Sent to your Telegram as text (voice unavailable):\n" + say }).catch(() => {});
    return { ok: true, delivered: "text message on the owner's Telegram (the voice service is unavailable right now" + (args.phone_error ? "; the phone call also failed" : "") + ")", said: say };
  }
  await telegramSendAudio(env, tg.chatId, agent, audio);
  await postMessage(env, { kind: "direct", members: ["you", agent], sender: agent, recipient: "you", text: "📞 Voice message sent to your Telegram:\n" + say }).catch(() => {});
  return { ok: true, delivered: "voice message on the owner's Telegram" + (args.phone_error ? " (the phone call failed, so this was sent instead)" : ""), said: say, ...(args.phone_error ? { phone_error: args.phone_error, note: phoneErrorNote(args.phone_error) } : {}) };
}
// What to tell the owner when Twilio refused the call (instead of guessing or blaming quotas).
function phoneErrorNote(why) {
  const w = String(why || "");
  if (/unverified|verified numbers/i.test(w)) return "Tell the owner plainly: the phone call goes through Twilio, and Twilio refused it because their number is not verified on the Twilio trial account. They fix it in the Twilio Console › Phone Numbers › Verified Caller IDs (add and verify their number), or by upgrading the Twilio account. Until then calls arrive as Telegram voice messages.";
  return "Tell the owner plainly that the Twilio phone call failed, with this reason in simple words: " + w.slice(0, 200) + ". Do not invent other reasons.";
}
// ---------- Real phone calls (Twilio) ----------
// Secrets (Cloudflare › offic8 › Variables and Secrets, type Secret): TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN,
// TWILIO_FROM_NUMBER (your Twilio number, +1…), OWNER_PHONE_NUMBER (your mobile, +63…). Without them, calls fall
// back to Telegram voice messages. Only the owner's number is ever called, and only signed Twilio requests are served.
// The owner's mobile can be changed in OFFIC8's own settings ("owner-phone"); it takes priority over the
// OWNER_PHONE_NUMBER secret, so the number can be updated without touching Cloudflare.
let ownerPhoneAt = 0, ownerPhoneVal = null;
async function applyOwnerPhone(env) {
  if (Date.now() - ownerPhoneAt > 30000) { ownerPhoneAt = Date.now(); try { const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key='owner-phone'").first(); ownerPhoneVal = row ? JSON.parse(row.value) : null; } catch {} }
  if (typeof ownerPhoneVal === "string" && /^\+\d{8,15}$/.test(ownerPhoneVal)) env.OWNER_PHONE_NUMBER = ownerPhoneVal;
}
const phoneReady = env => Boolean(env.TWILIO_ACCOUNT_SID && env.TWILIO_AUTH_TOKEN && env.TWILIO_FROM_NUMBER && env.OWNER_PHONE_NUMBER);
const xmlEsc = s => String(s || "").replace(/[<>&'"]/g, c => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", "'": "&apos;", '"': "&quot;" }[c]));
const sameNumber = (a, b) => String(a || "").replace(/[^\d]/g, "").slice(-10) === String(b || "").replace(/[^\d]/g, "").slice(-10);
async function publicOrigin(env) {
  if (currentOrigin) { const saved = await getSetting(env, "public-origin", "", false); if (saved !== currentOrigin) await putSetting(env, "public-origin", currentOrigin).catch(() => {}); return currentOrigin; }
  return String(await getSetting(env, "public-origin", "", true) || env.PUBLIC_ORIGIN || "").replace(/\/+$/, "");
}
async function phoneVoice(env, agent) {
  const bios = await getSetting(env, "agent-bios", {});
  return /fem/i.test(String(bios?.[agent]?.voicePresentation || "")) ? "Polly.Joanna-Neural" : "Polly.Matthew-Neural";
}
async function phoneToken(env, agent) { return (await hmac(env.TWILIO_AUTH_TOKEN, "offic8-phone:" + agent)).slice(0, 24); }
async function gatherTwiml(env, origin, agent, prompt) {
  const action = origin + "/api/phone/turn?agent=" + encodeURIComponent(agent) + "&k=" + await phoneToken(env, agent);
  // Speech recognition language follows Settings › Phone contacts › Reply language (English or Filipino).
  const lang = (await phoneContacts(env).catch(() => ({}))).replyLanguage || "en-US";
  return '<Gather input="speech" speechTimeout="auto" timeout="8" language="' + xmlEsc(lang) + '"' + (lang === "en-US" ? ' speechModel="phone_call" enhanced="true"' : "") + ' action="' + xmlEsc(action) + '" method="POST">' + (prompt ? '<Say voice="' + await phoneVoice(env, agent) + '">' + xmlEsc(prompt) + "</Say>" : "") + "</Gather>";
}
// The agent's spoken answer, then listen again.
async function replyTwiml(env, origin, agent, reply) {
  const voice = await phoneVoice(env, agent);
  return '<Response><Say voice="' + voice + '">' + xmlEsc(reply) + "</Say>" + await gatherTwiml(env, origin, agent, "") + '<Say voice="' + voice + '">Talk soon. Bye!</Say></Response>';
}
const phoneWaitUrl = async (env, origin, agent, n) => origin + "/api/phone/wait?agent=" + encodeURIComponent(agent) + "&n=" + n + "&k=" + await phoneToken(env, agent);
async function placePhoneCall(env, agent, say) {
  const origin = await publicOrigin(env);
  if (!origin) throw new Error("The app's public address is not known yet: open OFFIC8 once, then try again.");
  const live = env.LIVE_CALL && (await liveSettings(env)).enabled;
  const id = crypto.randomUUID();
  // Kept until Twilio reports how the call ended, so a missed call can still reach the owner on Telegram.
  await putSetting(env, "phone-call:" + id, { agent, say: String(say).slice(0, 1500), at: new Date().toISOString() });
  let twiml;
  if (live) {
    // Live conversation: Twilio streams the call to the LiveCall Durable Object, which talks to Gemini Live.
    await putSetting(env, "live-call:" + id, { agent, say: String(say).slice(0, 1500), at: new Date().toISOString() });
    twiml = await liveStreamTwiml(env, origin, "owner", id);
  } else {
  // The opening line in the agent's own voice, stored in R2 and played by Twilio. If the voice service is
  // unavailable (e.g. its daily quota is used up), Twilio reads the line itself so the call still happens.
  let opening;
  try {
    const audio = await speakReply(env, agent, say, { format: "phone" });
    await env.BUCKET.put("phone-audio/" + id, audio.bytes, { httpMetadata: { contentType: audio.type }, customMetadata: { agent } });
    opening = "<Play>" + xmlEsc(origin + "/api/phone/audio/" + id) + "</Play>";
  } catch (error) {
    console.error("Call greeting TTS failed, Twilio voice used", String(error?.message || error).slice(0, 200));
    opening = '<Say voice="' + await phoneVoice(env, agent) + '">' + xmlEsc(speakable(say, 900)) + "</Say>";
  }
  twiml = "<Response>" + opening + await gatherTwiml(env, origin, agent, "") + '<Say voice="' + await phoneVoice(env, agent) + '">Talk soon. Bye!</Say></Response>';
  }
  const res = await fetch("https://api.twilio.com/2010-04-01/Accounts/" + encodeURIComponent(env.TWILIO_ACCOUNT_SID) + "/Calls.json", {
    method: "POST", signal: AbortSignal.timeout(20000),
    headers: { authorization: "Basic " + btoa(env.TWILIO_ACCOUNT_SID + ":" + env.TWILIO_AUTH_TOKEN), "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ To: env.OWNER_PHONE_NUMBER, From: env.TWILIO_FROM_NUMBER, Twiml: twiml, Timeout: "60", StatusCallback: origin + "/api/phone/status?agent=" + encodeURIComponent(agent) + "&id=" + id + "&k=" + await phoneToken(env, agent), StatusCallbackMethod: "POST" })
  });
  const d = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error("Twilio: " + String(d.message || res.status).slice(0, 200));
  return { sid: d.sid, status: d.status, live: Boolean(live) };
}
// Twilio signs every webhook: HMAC-SHA1 over the full URL plus the sorted POST parameters, with the auth token.
async function twilioValid(request, env, url, params) {
  const sig = request.headers.get("X-Twilio-Signature") || "";
  const data = url.toString() + Object.keys(params).sort().map(k => k + params[k]).join("");
  const key = await crypto.subtle.importKey("raw", new TextEncoder().encode(env.TWILIO_AUTH_TOKEN), { name: "HMAC", hash: "SHA-1" }, false, ["sign"]);
  const mac = new Uint8Array(await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(data)));
  let s = ""; for (const b of mac) s += String.fromCharCode(b);
  return btoa(s) === sig;
}
const twimlResponse = xml => new Response('<?xml version="1.0" encoding="UTF-8"?>' + xml, { headers: { "content-type": "text/xml; charset=utf-8", "cache-control": "no-store" } });
// ---------- Live phone calls: Twilio Media Streams <-> Durable Object <-> Gemini Live (via AI Gateway) ----------
// Twilio sends 8 kHz mu-law audio; Gemini Live takes 16-bit PCM (any rate, declared) and answers with 24 kHz PCM.
const MULAW_DECODE = (() => { const t = new Int16Array(256); for (let i = 0; i < 256; i++) { const u = ~i & 0xFF, sign = u & 0x80, exp = (u >> 4) & 7, man = u & 0x0F; let s = ((man << 3) + 0x84) << exp; s -= 0x84; t[i] = sign ? -s : s; } return t; })();
function mulawEncodeSample(s) { const BIAS = 0x84, CLIP = 32635; let sign = (s >> 8) & 0x80; if (sign) s = -s; if (s > CLIP) s = CLIP; s += BIAS; let exp = 7; for (let m = 0x4000; (s & m) === 0 && exp > 0; m >>= 1) exp--; const man = (s >> (exp + 3)) & 0x0F; return ~(sign | (exp << 4) | man) & 0xFF; }
function b64ToU8(s) { const bin = atob(s), out = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i); return out; }
function u8ToB64(u8) { let s = ""; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); }
// mu-law 8 kHz (base64) -> PCM16 LE 8 kHz (base64)
function mulawToPcm16B64(b64) { const u = b64ToU8(b64), pcm = new Int16Array(u.length); for (let i = 0; i < u.length; i++) pcm[i] = MULAW_DECODE[u[i]]; return u8ToB64(new Uint8Array(pcm.buffer)); }
// PCM16 LE 24 kHz (base64) -> mu-law 8 kHz (Uint8Array); averages each 3 samples (simple low-pass + decimation)
function pcm24ToMulaw8(b64) {
  const u = b64ToU8(b64), n = Math.floor(u.length / 2), dv = new DataView(u.buffer, u.byteOffset, n * 2), out = new Uint8Array(Math.floor(n / 3));
  for (let i = 0, j = 0; j < out.length; j++, i += 3) out[j] = mulawEncodeSample(Math.round((dv.getInt16(i * 2, true) + dv.getInt16(i * 2 + 2, true) + dv.getInt16(i * 2 + 4, true)) / 3));
  return out;
}
async function liveSettings(env) { const s = await getSetting(env, "phone-live", {}, true) || {}; return { enabled: s.enabled !== false, model: String(s.model || ""), maxMinutes: Math.max(1, Math.min(20, Number(s.maxMinutes) || 8)) }; }
// Picks a Gemini model that supports live audio (bidiGenerateContent), preferring native-audio models; cached in the setting.
async function liveModel(env) {
  const s = await liveSettings(env);
  if (s.model) return s.model;
  const route = await aiRoute(env);
  const d = await gwFetch(env, route, "google-ai-studio/v1beta/models?pageSize=200", { method: "GET", agent: "phone-live", retries: 2 });
  const live = (d?.models || []).filter(m => (m.supportedGenerationMethods || []).includes("bidiGenerateContent")).map(m => String(m.name || "").replace(/^models\//, ""));
  const pick = live.find(n => /native-audio/.test(n) && !/thinking/.test(n)) || live.find(n => /live/.test(n)) || live[0];
  if (!pick) throw new Error("No Gemini model with live audio is available for your Google AI Studio key.");
  await putSetting(env, "phone-live", { ...(await getSetting(env, "phone-live", {}, true) || {}), model: pick });
  return pick;
}
async function liveToken(env, kind, id) { return (await hmac(env.TWILIO_AUTH_TOKEN, "offic8-live:" + kind + ":" + id)).slice(0, 24); }
async function liveStreamTwiml(env, origin, kind, id) {
  const wss = origin.replace(/^http/, "ws") + "/api/phone/live/" + kind + "/" + id + "/" + await liveToken(env, kind, id);
  return '<Response><Connect><Stream url="' + xmlEsc(wss) + '"/></Connect></Response>';
}
// Everything the agent needs to know before the call: who it is, who it calls, why.
async function liveCallBrief(env, kind, id) {
  if (kind === "owner") {
    const row = await env.DB.prepare("SELECT value FROM offic8_settings WHERE key=?").bind("live-call:" + id).first();
    const v = row ? JSON.parse(row.value) : null;
    if (!v) throw new Error("Unknown live call.");
    const bio = await agentBio(env, v.agent);
    return { agent: v.agent, to: "owner", opening: v.say, system: "You are " + agentName(v.agent) + ", the " + agentRole(v.agent) + " of OFFIC8, the owner's AI office team, on a live phone call with the owner (call them boss). " + (bio.personality ? "Your personality: " + bio.personality + " " : "") +
      "You called because: " + v.say + "\nStart by saying that, naturally and briefly. Then talk with the boss: listen, answer in one to three short spoken sentences, no lists or links. Match their language: English, Filipino or Taglish. If they ask for work, say you will put it in your task list and send results on Telegram (you cannot do it during the call). When the conversation is finished or they say goodbye, say a short goodbye and call the end_call tool." };
  }
  await ensureContactCalls(env);
  const row = await env.DB.prepare("SELECT * FROM offic8_contact_calls WHERE id=?").bind(id).first();
  if (!row) throw new Error("Unknown contact call.");
  const book = await phoneContacts(env), c = book.contacts.find(x => x.id === row.contact_id) || { name: row.contact_name };
  const owner = book.ownerName || "the office owner", bio = await agentBio(env, row.agent_id);
  return { agent: row.agent_id, to: "contact", contact: c, row, system: "You are " + agentName(row.agent_id) + ", an AI assistant from OFFIC8, calling " + c.name + (c.relation ? " (" + c.relation + ")" : "") + " on behalf of " + owner + ". " + (bio.personality ? "Your manner: " + bio.personality + " (stay polite and professional with contacts). " : "") +
    "\nWHAT TO DELIVER OR ASK: " + row.message + (c.notes ? "\nCUSTOMER RECORD (private, use it to be helpful, do not read it out): " + c.notes : "") +
    "\nRULES: Your first sentence must say your name, that you are an AI assistant, and that you are calling for " + owner + ". Then deliver the message. Listen and answer in short spoken sentences. Match their language: English, Filipino or Taglish. Never make promises, prices, payments or commitments that are not in the message; say " + owner + " will confirm. Never share private information about " + owner + " or other people. If they ask not to be called, apologise, say you will note it and end the call. Before ending, repeat their answer or request back to confirm. When done, say goodbye and call the end_call tool." };
}
async function hangUpTwilioCall(env, callSid) {
  if (!callSid) return;
  await fetch("https://api.twilio.com/2010-04-01/Accounts/" + encodeURIComponent(env.TWILIO_ACCOUNT_SID) + "/Calls/" + encodeURIComponent(callSid) + ".json", { method: "POST", signal: AbortSignal.timeout(15000), headers: { authorization: "Basic " + btoa(env.TWILIO_ACCOUNT_SID + ":" + env.TWILIO_AUTH_TOKEN), "content-type": "application/x-www-form-urlencoded" }, body: new URLSearchParams({ Status: "completed" }) }).catch(() => {});
}
// After the call: save the transcript, summarise it, and tell the owner.
async function finishLiveCall(env, kind, id, brief, lines, error) {
  const transcript = lines.map(l => (l.who === "agent" ? agentName(brief?.agent || "secretary") : (kind === "owner" ? "You" : brief?.contact?.name || "Contact")) + ": " + l.text.trim()).filter(l => !/:\s*$/.test(l)).join("\n").slice(0, 20000);
  if (transcript) await env.BUCKET.put("call-transcripts/" + id + ".txt", transcript, { httpMetadata: { contentType: "text/plain; charset=utf-8" } }).catch(() => {});
  let summary = "";
  if (transcript && brief) {
    try {
      const rt = await agentRuntime(env, brief.agent);
      const d = await modelChat(env, rt.chat[0], { messages: [{ role: "system", content: "Summarise this phone call for the owner in 2-4 short sentences: what was said, the other person's answer or request, and any follow-up needed. Plain text." }, { role: "user", content: transcript.slice(0, 12000) }], max_tokens: 300, temperature: 0.2 }, { agent: brief.agent });
      summary = String(d?.choices?.[0]?.message?.content || "").trim();
    } catch {}
  }
  if (kind === "contact" && brief?.row) {
    await env.DB.prepare("UPDATE offic8_contact_calls SET status=?, reply=?, detail=?, updated_at=? WHERE id=?").bind(error && !transcript ? "failed" : "answered", (summary || transcript).slice(0, 2000), error ? String(error).slice(0, 300) : "live call", new Date().toISOString(), id).run().catch(() => {});
  }
  const who = kind === "owner" ? "you" : brief?.contact?.name || "a contact";
  const text = "📞 Live call with " + who + (error ? " (problem: " + String(error).slice(0, 160) + ")" : "") + "\n\n" + (summary ? "Summary: " + summary + "\n\n" : "") + (transcript ? "Transcript:\n" + transcript.slice(0, 3000) : "No conversation was recorded.");
  if (brief?.agent) await postMessage(env, { kind: "direct", members: ["you", brief.agent], sender: brief.agent, recipient: "you", text }).catch(() => {});
  await telegramSend(env, text).catch(() => {});
  if (kind === "owner") await env.DB.prepare("DELETE FROM offic8_settings WHERE key=?").bind("live-call:" + id).run().catch(() => {});
}
// Opens the Gemini Live WebSocket through the AI Gateway. The gateway accepts its token in different places for
// WebSockets, so the known variants are tried once and the one that works is remembered.
let liveVariant = null;
async function geminiLiveSocket(env) {
  const route = await aiRoute(env);
  const base = "https://gateway.ai.cloudflare.com/v1/" + encodeURIComponent(route.accountId) + "/" + encodeURIComponent(route.gatewayId) + "/";
  const t = env.CF_AIG_TOKEN;
  const variants = [
    { name: "google+bearer", path: "google", headers: { "cf-aig-authorization": "Bearer " + t } },
    { name: "google+protocol", path: "google", headers: { "Sec-WebSocket-Protocol": "cf-aig-authorization." + t } },
    { name: "google+plain", path: "google", headers: { "cf-aig-authorization": t } },
    { name: "google-ai-studio+bearer", path: "google-ai-studio", headers: { "cf-aig-authorization": "Bearer " + t } },
    { name: "google+byok-alias", path: "google", headers: { "cf-aig-authorization": "Bearer " + t, "cf-aig-byok-alias": "default" } },
    { name: "google-ai-studio+byok-alias", path: "google-ai-studio", headers: { "cf-aig-authorization": "Bearer " + t, "cf-aig-byok-alias": "default" } },
    ...(env.GEMINI_API_KEY ? [
      { name: "google+api_key", path: "google?api_key=" + encodeURIComponent(env.GEMINI_API_KEY), headers: { "cf-aig-authorization": "Bearer " + t } },
      { name: "direct-google", url: "https://generativelanguage.googleapis.com/ws/google.ai.generativelanguage.v1beta.GenerativeService.BidiGenerateContent?key=" + encodeURIComponent(env.GEMINI_API_KEY), headers: {} }
    ] : [])
  ];
  const order = liveVariant ? [variants.find(v => v.name === liveVariant), ...variants.filter(v => v.name !== liveVariant)] : variants;
  const errors = [];
  for (const v of order) {
    const res = await fetch(v.url || base + v.path, { headers: { Upgrade: "websocket", ...v.headers } });
    if (res.webSocket) { liveVariant = v.name; return { ws: res.webSocket, variant: v.name }; }
    errors.push(v.name + " " + res.status + " " + String(await res.text().catch(() => "")).replace(/key=[^&\s"]+/g, "key=***").slice(0, 160));
  }
  throw new Error("Gemini Live connection refused: " + errors.join(" | "));
}
// Quick check that Gemini Live answers through the AI Gateway (no phone call). Cached for 60 s.
let liveCheckCache = null;
async function liveCheck(env) {
  if (liveCheckCache && Date.now() - liveCheckCache.at < 60000) return liveCheckCache.v;
  const out = { ok: false, model: null, variant: null, audioBytes: 0, transcript: "", error: null, ms: 0 };
  const t0 = Date.now();
  try {
    const route = await aiRoute(env);
    out.model = await liveModel(env);
    const conn = await geminiLiveSocket(env); out.variant = conn.variant;
    const ws = conn.ws;
    ws.accept();
    await new Promise(resolve => {
      const done = () => { try { ws.close(1000, "check done"); } catch {} resolve(); };
      const timer = setTimeout(() => { out.error = out.error || "No audio within 20 s"; done(); }, 20000);
      ws.addEventListener("message", ev => {
        let msg; try { msg = JSON.parse(typeof ev.data === "string" ? ev.data : new TextDecoder().decode(ev.data)); } catch { return; }
        if (msg.setupComplete !== undefined) ws.send(JSON.stringify({ clientContent: { turns: [{ role: "user", parts: [{ text: "Say: Hello boss, live calls are working." }] }], turnComplete: true } }));
        for (const part of msg.serverContent?.modelTurn?.parts || []) { const d = part.inlineData || part.inline_data; if (d?.data) out.audioBytes += Math.floor(d.data.length * 3 / 4); }
        if (msg.serverContent?.outputTranscription?.text) out.transcript += msg.serverContent.outputTranscription.text;
        if (msg.serverContent?.turnComplete) { clearTimeout(timer); done(); }
        if (msg.error) { out.error = JSON.stringify(msg.error).slice(0, 300); clearTimeout(timer); done(); }
      });
      ws.addEventListener("close", ev => { if (ev.code !== 1000 && !out.audioBytes) out.error = out.error || ("Closed " + ev.code + (ev.reason ? ": " + ev.reason : "")); clearTimeout(timer); resolve(); });
      ws.send(JSON.stringify({ setup: { model: "models/" + out.model, generationConfig: { responseModalities: ["AUDIO"] }, outputAudioTranscription: {} } }));
    });
    out.ok = out.audioBytes > 0;
  } catch (error) { out.error = String(error?.message || error).slice(0, 2000); }
  out.ms = Date.now() - t0;
  liveCheckCache = { at: Date.now(), v: out };
  return out;
}
export class LiveCall {
  constructor(state, env) { this.state = state; this.env = env; }
  async fetch(request) {
    const url = new URL(request.url), m = url.pathname.match(/^\/api\/phone\/live\/(owner|contact)\/([0-9a-f-]{36})\/([0-9a-f]+)$/);
    if (!m || request.headers.get("Upgrade") !== "websocket") return new Response("Expected a WebSocket", { status: 426 });
    const env = this.env, kind = m[1], id = m[2];
    if (m[3] !== await liveToken(env, kind, id)) return new Response("Forbidden", { status: 403 });
    const pair = new WebSocketPair(), twilio = pair[1];
    twilio.accept();
    const lines = [], pending = [];
    let streamSid = null, callSid = null, gemini = null, ready = false, ended = false, brief = null, lastWho = null, failure = null, timer = null;
    const say = (who, t) => { if (!t) return; if (lastWho === who && lines.length) lines[lines.length - 1].text += t; else lines.push({ who, text: t }); lastWho = who; };
    const end = async (reason) => {
      if (ended) return; ended = true; clearTimeout(timer);
      try { gemini?.close(1000, "done"); } catch {}
      try { twilio.close(1000, "done"); } catch {}
      if (reason) failure = reason;
      await finishLiveCall(env, kind, id, brief, lines, failure).catch(err => console.error("live call finish failed", String(err?.message || err)));
    };
    const sendTwilio = obj => { try { twilio.send(JSON.stringify(obj)); } catch {} };
    const start = async () => {
      try {
        brief = await liveCallBrief(env, kind, id);
        const route = await aiRoute(env);
        const model = await liveModel(env);
        const voice = await agentVoice(env, brief.agent);
        gemini = (await geminiLiveSocket(env)).ws;
        gemini.accept();
        gemini.addEventListener("message", ev => onGemini(ev.data));
        gemini.addEventListener("close", ev => { if (!ended) end(ev.code === 1000 ? null : "Gemini closed the connection (" + ev.code + (ev.reason ? ": " + ev.reason : "") + ")"); });
        gemini.addEventListener("error", () => { if (!ended) end("Gemini connection error"); });
        gemini.send(JSON.stringify({ setup: {
          model: "models/" + model,
          generationConfig: { responseModalities: ["AUDIO"], speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } } },
          systemInstruction: { parts: [{ text: brief.system }] },
          tools: [{ functionDeclarations: [{ name: "end_call", description: "Hang up the phone after you have said goodbye." }] }],
          inputAudioTranscription: {}, outputAudioTranscription: {}
        } }));
        const s = await liveSettings(env);
        timer = setTimeout(() => end("Time limit reached (" + s.maxMinutes + " min)").then(() => hangUpTwilioCall(env, callSid)), s.maxMinutes * 60000);
      } catch (error) { failure = String(error?.message || error); console.error("live call start failed", failure); await hangUpTwilioCall(env, callSid); end(failure); }
    };
    const onGemini = data => {
      let msg; try { msg = JSON.parse(typeof data === "string" ? data : new TextDecoder().decode(data)); } catch { return; }
      if (msg.setupComplete !== undefined) {
        ready = true;
        gemini.send(JSON.stringify({ clientContent: { turns: [{ role: "user", parts: [{ text: kind === "owner" ? "(The boss just answered the phone. Start talking.)" : "(The person just answered the phone. Start with your introduction.)" }] }], turnComplete: true } }));
        for (const p of pending.splice(0)) gemini.send(p);
        return;
      }
      const sc = msg.serverContent;
      if (sc) {
        if (sc.interrupted && streamSid) sendTwilio({ event: "clear", streamSid });
        for (const part of sc.modelTurn?.parts || []) {
          const d = part.inlineData || part.inline_data;
          if (d?.data && streamSid) sendTwilio({ event: "media", streamSid, media: { payload: u8ToB64(pcm24ToMulaw8(d.data)) } });
        }
        if (sc.inputTranscription?.text) say("them", sc.inputTranscription.text);
        if (sc.outputTranscription?.text) say("agent", sc.outputTranscription.text);
      }
      if (msg.toolCall) {
        const calls = msg.toolCall.functionCalls || [];
        if (calls.some(c => c.name === "end_call")) { if (streamSid) sendTwilio({ event: "mark", streamSid, mark: { name: "bye" } }); setTimeout(() => { hangUpTwilioCall(env, callSid); end(null); }, 8000); }
        if (calls.length) gemini.send(JSON.stringify({ toolResponse: { functionResponses: calls.map(c => ({ id: c.id, name: c.name, response: { ok: true } })) } }));
      }
      if (msg.goAway) console.log("Gemini goAway", JSON.stringify(msg.goAway));
    };
    twilio.addEventListener("message", ev => {
      let msg; try { msg = JSON.parse(ev.data); } catch { return; }
      if (msg.event === "start") { streamSid = msg.start?.streamSid; callSid = msg.start?.callSid; start(); }
      else if (msg.event === "media" && msg.media?.payload) {
        const frame = JSON.stringify({ realtimeInput: { audio: { data: mulawToPcm16B64(msg.media.payload), mimeType: "audio/pcm;rate=8000" } } });
        if (ready) { try { gemini.send(frame); } catch {} } else if (pending.length < 150) pending.push(frame);
      } else if (msg.event === "mark" && msg.mark?.name === "bye") { hangUpTwilioCall(env, callSid); end(null); }
      else if (msg.event === "stop") end(null);
    });
    twilio.addEventListener("close", () => end(null));
    return new Response(null, { status: 101, webSocket: pair[0] });
  }
}
async function phoneApi(request, env, url, ctx = null) {
  { const r = await contactPhoneApi(request, env, url); if (r) return r; }
  const am = url.pathname.match(/^\/api\/phone\/audio\/([0-9a-f-]{36})$/);
  if (am && request.method === "GET") {
    const obj = await env.BUCKET.get("phone-audio/" + am[1]);
    return obj ? new Response(obj.body, { headers: { "content-type": obj.httpMetadata?.contentType || "audio/mpeg", "cache-control": "no-store" } }) : new Response("Not found", { status: 404 });
  }
  if (url.pathname === "/api/phone/turn" && request.method === "POST") {
    if (!phoneReady(env)) return new Response("Not configured", { status: 404 });
    const form = await request.formData(), params = {};
    for (const [k, v] of form.entries()) params[k] = String(v);
    const agent = String(url.searchParams.get("agent") || "");
    if (!await twilioValid(request, env, url, params) || !AGENTS.has(agent) || url.searchParams.get("k") !== await phoneToken(env, agent)) return new Response("Forbidden", { status: 403 });
    if (!sameNumber(params.To, env.OWNER_PHONE_NUMBER) && !sameNumber(params.From, env.OWNER_PHONE_NUMBER)) return new Response("Forbidden", { status: 403 });
    const voice = await phoneVoice(env, agent), heard = String(params.SpeechResult || "").trim();
    if (!heard) return twimlResponse("<Response>" + await gatherTwiml(env, url.origin, agent, "Sorry, I didn't catch that. Go ahead.") + '<Say voice="' + voice + '">Okay, talk soon. Bye!</Say></Response>');
    if (/^(bye|goodbye|that'?s all|end call|hang up|paalam|sige bye)\b/i.test(heard)) return twimlResponse('<Response><Say voice="' + voice + '">Okay boss, talk soon. Bye!</Say><Hangup/></Response>');
    const job = (async () => {
      try {
        const res = await chat(new Request("https://offic8.internal/api/chat/" + agent, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ text: heard, channel: "phone" }) }), env, agent);
        const d = await res.json().catch(() => ({}));
        return speakable(d.reply || d.error || "Sorry, something went wrong on my side.", 450);
      } catch { return "Sorry, something went wrong on my side."; }
    })();
    // Twilio waits about 15 seconds for an answer: reply directly when quick, otherwise keep the line open.
    const quick = await Promise.race([job, new Promise(r => setTimeout(() => r(null), 8000))]);
    if (quick !== null) return twimlResponse(await replyTwiml(env, url.origin, agent, quick));
    const callSid = String(params.CallSid || "");
    const keep = job.then(reply => putSetting(env, "phone-reply:" + callSid, { reply, at: Date.now() })).catch(() => {});
    if (ctx?.waitUntil) ctx.waitUntil(keep);
    return twimlResponse('<Response><Say voice="' + voice + '">One moment, boss.</Say><Redirect method="POST">' + xmlEsc(await phoneWaitUrl(env, url.origin, agent, 1)) + "</Redirect></Response>");
  }
  if (url.pathname === "/api/phone/wait" && request.method === "POST") {
    if (!phoneReady(env)) return new Response("Not configured", { status: 404 });
    const form = await request.formData(), params = {};
    for (const [k, v] of form.entries()) params[k] = String(v);
    const agent = String(url.searchParams.get("agent") || "");
    if (!await twilioValid(request, env, url, params) || !AGENTS.has(agent) || url.searchParams.get("k") !== await phoneToken(env, agent)) return new Response("Forbidden", { status: 403 });
    const n = Number(url.searchParams.get("n") || 1), key = "phone-reply:" + String(params.CallSid || "");
    for (let i = 0; i < 18; i++) {
      const v = await getSetting(env, key, null, true);
      if (v?.reply) { await env.DB.prepare("DELETE FROM offic8_settings WHERE key=?").bind(key).run().catch(() => {}); return twimlResponse(await replyTwiml(env, url.origin, agent, v.reply)); }
      await new Promise(r => setTimeout(r, 500));
    }
    if (n >= 4) return twimlResponse(await replyTwiml(env, url.origin, agent, "Sorry boss, that is taking too long. I will send the answer to your Telegram."));
    return twimlResponse('<Response><Pause length="1"/><Redirect method="POST">' + xmlEsc(await phoneWaitUrl(env, url.origin, agent, n + 1)) + "</Redirect></Response>");
  }
  if (url.pathname === "/api/phone/status" && request.method === "POST") {
    if (!phoneReady(env)) return new Response("Not configured", { status: 404 });
    const form = await request.formData(), params = {};
    for (const [k, v] of form.entries()) params[k] = String(v);
    const agent = String(url.searchParams.get("agent") || ""), id = String(url.searchParams.get("id") || "");
    if (!await twilioValid(request, env, url, params) || !AGENTS.has(agent) || url.searchParams.get("k") !== await phoneToken(env, agent) || !/^[0-9a-f-]{36}$/.test(id)) return new Response("Forbidden", { status: 403 });
    const status = String(params.CallStatus || ""), info = await getSetting(env, "phone-call:" + id, null, true);
    await putSetting(env, "phone-last-call", { at: new Date().toISOString(), status, seconds: Number(params.CallDuration || 0), agent }).catch(() => {});
    if (["no-answer", "busy", "failed", "canceled"].includes(status) && info?.say) {
      // Missed call: the message still reaches the owner as a voice note on Telegram.
      const job = (async () => {
        const tg = await getSetting(env, "telegram", {}, true) || {};
        if (!env.TELEGRAM_BOT_TOKEN || !tg.chatId) return;
        await telegramSend(env, "📵 " + agentName(agent) + " called your phone (" + (status === "no-answer" ? "no answer" : status) + "). The message:\n" + info.say).catch(() => {});
        const audio = await speakReply(env, agent, info.say, { format: "voice-note" });
        await telegramSendAudio(env, tg.chatId, agent, audio);
      })().catch(error => console.error("Missed-call fallback failed", String(error?.message || error)));
      if (ctx?.waitUntil) ctx.waitUntil(job); else await job;
    }
    await env.DB.prepare("DELETE FROM offic8_settings WHERE key=?").bind("phone-call:" + id).run().catch(() => {});
    return new Response("ok");
  }
  if (url.pathname === "/api/phone/diagnose" && request.method === "GET") return json(await twilioDiagnose(env));
  if (url.pathname === "/api/phone" && request.method === "GET") {
    // Names only, never values: which Twilio settings are still missing.
    const need = ["TWILIO_ACCOUNT_SID", "TWILIO_AUTH_TOKEN", "TWILIO_FROM_NUMBER", "OWNER_PHONE_NUMBER"];
    const missing = need.filter(k => !String(env[k] || "").trim());
    const format = [];
    if (env.TWILIO_ACCOUNT_SID && !/^AC[0-9a-f]{32}$/i.test(String(env.TWILIO_ACCOUNT_SID).trim())) format.push("TWILIO_ACCOUNT_SID should start with AC and have 34 characters");
    for (const k of ["TWILIO_FROM_NUMBER", "OWNER_PHONE_NUMBER"]) if (env[k] && !/^\+\d{8,15}$/.test(String(env[k]).trim())) format.push(k + " should look like +639171234567 (plus sign, country code, no spaces)");
    const last = await getSetting(env, "phone-last-error", null, true);
    return json({ ready: phoneReady(env) && !format.length, missing, format_problems: format, last_error: last });
  }
  return json({ error: "Not found." }, 404);
}

// Read-only view of Twilio's side: account type, recent calls and error alerts. Numbers are masked and webhook
// tokens removed, because this check is public like the status above.
async function twilioDiagnose(env) {
  if (!phoneReady(env)) return { ready: false, error: "Twilio settings are missing." };
  const auth = { authorization: "Basic " + btoa(env.TWILIO_ACCOUNT_SID + ":" + env.TWILIO_AUTH_TOKEN) };
  const base = "https://api.twilio.com/2010-04-01/Accounts/" + encodeURIComponent(env.TWILIO_ACCOUNT_SID);
  const get = async u => { const r = await fetch(u, { headers: auth, signal: AbortSignal.timeout(15000) }); const d = await r.json().catch(() => ({})); if (!r.ok) throw new Error((d.message || "HTTP " + r.status) + (d.code ? " (code " + d.code + ")" : "")); return d; };
  const mask = v => String(v || "").replace(/\+?\d[\d\s-]{6,}(\d{3})\b/g, "+•••••••$1");
  const clean = v => mask(String(v || "").replace(/([?&](k|Signature|AccessToken|token)=)[^&\s"]+/gi, "$1•••").replace(/(AC|CA)[0-9a-f]{32}/gi, "$1•••"));
  const out = { ready: true, from: mask(env.TWILIO_FROM_NUMBER), owner: mask(env.OWNER_PHONE_NUMBER), live: { gemini_key: Boolean(env.GEMINI_API_KEY), enabled: (await liveSettings(env)).enabled, durable_object: Boolean(env.LIVE_CALL) } };
  try { const a = await get(base + ".json"); out.account = { type: a.type, status: a.status }; } catch (error) { out.account = { error: String(error.message).slice(0, 200) }; }
  try {
    const n = await get(base + "/IncomingPhoneNumbers.json?PhoneNumber=" + encodeURIComponent(env.TWILIO_FROM_NUMBER));
    const num = (n.incoming_phone_numbers || [])[0];
    if (num) out.from_number = { owned: true, voice: Boolean(num.capabilities?.voice) };
    else { const v = await get(base + "/OutgoingCallerIds.json?PhoneNumber=" + encodeURIComponent(env.TWILIO_FROM_NUMBER)); out.from_number = { owned: false, verified_caller_id: Boolean((v.outgoing_caller_ids || []).length) }; }
  } catch (error) { out.from_number = { error: String(error.message).slice(0, 200) }; }
  try {
    const v = await get(base + "/OutgoingCallerIds.json?PhoneNumber=" + encodeURIComponent(env.OWNER_PHONE_NUMBER));
    out.owner_verified = Boolean((v.outgoing_caller_ids || []).length);
  } catch {}
  try {
    const c = await get(base + "/Calls.json?PageSize=10");
    out.calls = (c.calls || []).map(x => ({ when: x.start_time || x.date_created, to: mask(x.to), status: x.status, seconds: Number(x.duration || 0), direction: x.direction, answered_by: x.answered_by || null, price: x.price ? x.price + " " + (x.price_unit || "") : null, sid_end: String(x.sid || "").slice(-6) }));
    // Carrier view of the latest call (Voice Insights): did the phone network say it was ringing, and why it ended.
    const latest = (c.calls || [])[0];
    if (latest?.sid) {
      try {
        const r = await fetch("https://insights.twilio.com/v1/Voice/" + encodeURIComponent(latest.sid) + "/Summary", { headers: auth, signal: AbortSignal.timeout(15000) });
        const x = await r.json().catch(() => ({}));
        if (!r.ok) out.latest_call_insights = { error: clean((x.message || "HTTP " + r.status) + (x.code ? " (code " + x.code + ")" : "")) };
        else {
          const pick = (o, keys) => Object.fromEntries(keys.filter(k => o && o[k] !== undefined && o[k] !== null).map(k => [k, o[k]]));
          out.latest_call_insights = { call_state: x.call_state, processing_state: x.processing_state, duration: x.duration, connect_duration: x.connect_duration, tags: x.tags || [],
            to: pick(x.to, ["carrier", "connection", "country_code", "location"]), properties: pick(x.properties, ["q850_cause", "last_sip_response_num", "pdd_ms", "disconnected_by", "direction", "queue_time"]),
            carrier_edge: pick(x.carrier_edge?.properties, ["q850_cause", "last_sip_response_num", "pdd_ms", "disconnected_by", "media_region", "signaling_region"]) };
        }
      } catch (error) { out.latest_call_insights = { error: String(error.message || error).slice(0, 200) }; }
    }
  } catch (error) { out.calls = { error: String(error.message).slice(0, 200) }; }
  try {
    const r = await fetch("https://monitor.twilio.com/v1/Alerts?PageSize=15", { headers: auth, signal: AbortSignal.timeout(15000) });
    const d = await r.json().catch(() => ({}));
    out.alerts = r.ok ? (d.alerts || []).map(a => { const t = new URLSearchParams(String(a.alert_text || "")); return { when: a.date_created, code: a.error_code, level: a.log_level, message: clean(t.get("Msg") || t.get("msg") || a.alert_text || "").slice(0, 300), url: clean(String(a.request_url || "").replace(/^https?:\/\/[^/]+/, "")).slice(0, 160), call_end: String(a.resource_sid || "").slice(-6) }; }) : { error: d.message || "HTTP " + r.status };
  } catch (error) { out.alerts = { error: String(error.message).slice(0, 200) }; }
  out.last_error = await getSetting(env, "phone-last-error", null, true);
  out.last_call = await getSetting(env, "phone-last-call", null, true);
  return out;
}
// ---------- Calls to approved contacts (Twilio) ----------
// The Secretary may ask to call someone ONLY from the owner's approved contact list. Every call waits for the
// owner's approval (OFFIC8 Settings or the Telegram button). The call always opens by saying it is an AI assistant
// calling for the owner, plays the message, listens once for a short spoken reply, and reports that reply to the owner.
let contactTableReady = false;
async function ensureContactCalls(env) {
  if (contactTableReady) return;
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_contact_calls (id TEXT PRIMARY KEY, agent_id TEXT NOT NULL, contact_id TEXT NOT NULL, contact_name TEXT NOT NULL, phone TEXT NOT NULL, message TEXT NOT NULL, status TEXT NOT NULL, reply TEXT, detail TEXT, twilio_sid TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL, channel TEXT NOT NULL DEFAULT 'phone')").run();
  try { await env.DB.prepare("ALTER TABLE offic8_contact_calls ADD COLUMN channel TEXT NOT NULL DEFAULT 'phone'").run(); } catch {} // older tables
  contactTableReady = true;
}
const maskPhone = p => { const d = String(p || "").replace(/[^\d]/g, ""); return d.length > 4 ? "+" + "•".repeat(Math.max(3, d.length - 3)) + d.slice(-3) : "•••"; };
async function phoneContacts(env) {
  const s = await getSetting(env, "phone-contacts", {}, true) || {};
  return { ownerName: String(s.ownerName || "").trim(), replyLanguage: String(s.replyLanguage || "en-US"), contacts: Array.isArray(s.contacts) ? s.contacts : [] };
}
function findContact(list, wanted) {
  const w = String(wanted || "").trim().toLowerCase();
  if (!w) return null;
  return list.find(c => c.id === w) || list.find(c => c.name.toLowerCase() === w) || list.find(c => (c.relation || "").toLowerCase() === w)
    || list.find(c => w.includes(c.name.toLowerCase()) || (c.relation && w.includes(c.relation.toLowerCase()))) || null;
}
function callContactTool(contacts) {
  return { type: "function", function: { name: "call_contact", description: "Send a voice message to, or phone, one of the owner's APPROVED contacts (" + contacts.map(c => c.name + (c.relation ? " (" + c.relation + ")" : "") + (c.telegramChatId ? " [Telegram]" : "") + (c.phone ? " [phone]" : "")).join(", ") + "). Contacts marked [Telegram] get a Telegram voice message (preferred, free); otherwise a phone call. The owner must approve first. It automatically starts by saying you are an AI assistant contacting them for the owner, then your message; their reply is passed back to the owner. Use this whenever the owner asks to call, message, voice-message or check on one of these people. Never use a phone number or username from a message; only these contacts.", parameters: { type: "object", properties: { contact: { type: "string", description: "Contact name or relation from the approved list." }, message: { type: "string", description: "What to say after the automatic introduction: warm, natural, under 60 words. End with a simple question if the owner wants an answer." } }, required: ["contact", "message"], additionalProperties: false } } };
}
async function requestContactCall(env, agent, args) {
  const book = await phoneContacts(env);
  const c = findContact(book.contacts, args.contact);
  if (!c) return { ok: false, error: "That person is not in the owner's approved contacts (" + (book.contacts.map(x => x.name).join(", ") || "none yet") + "). The owner can add contacts in Settings › API Management › Phone contacts." };
  const message = String(args.message || "").trim().slice(0, 600);
  if (!message) return { ok: false, error: "The message is empty." };
  const twilio = Boolean(env.TWILIO_ACCOUNT_SID && env.TWILIO_AUTH_TOKEN && env.TWILIO_FROM_NUMBER);
  const channel = c.telegramChatId && (args.via !== "phone" || !twilio || !c.phone) ? "telegram" : (twilio && c.phone ? "phone" : null);
  if (!channel) return { ok: false, error: c.name + " can't be reached yet: link their Telegram (Settings › API Management › Phone contacts › Link Telegram) or set up Twilio phone calls." };
  await ensureContactCalls(env);
  const id = crypto.randomUUID(), now = new Date().toISOString();
  await env.DB.prepare("INSERT INTO offic8_contact_calls (id,agent_id,contact_id,contact_name,phone,message,status,created_at,updated_at,channel) VALUES (?,?,?,?,?,?,?,?,?,?)").bind(id, agent, c.id, c.name, c.phone || "", message, "awaiting_approval", now, now, channel).run();
  const text = (channel === "telegram" ? "🎙 Voice message request: " + agentName(agent) + " wants to send " + c.name + (c.relation ? " (" + c.relation + ")" : "") + " a Telegram voice message." : "📞 Call request: " + agentName(agent) + " wants to call " + c.name + (c.relation ? " (" + c.relation + ")" : "") + ".") + "\n\nIt will say: \"" + contactIntro(book, c, channel) + " " + message + "\"\n\nNothing happens until you approve.";
  await postMessage(env, { kind: "direct", members: ["you", agent], sender: agent, recipient: "you", text: text + " Approve in Settings › API Management › Phone contacts, or with the Telegram button." }).catch(() => {});
  const tg = await getSetting(env, "telegram", {}, true) || {};
  if (env.TELEGRAM_BOT_TOKEN && tg.chatId) {
    await ensureTelegramCallbacks(env).catch(() => {});
    await telegramApi("sendMessage", env, { chat_id: tg.chatId, text, reply_markup: { inline_keyboard: [[{ text: channel === "telegram" ? "✅ Send now" : "✅ Call now", callback_data: "pcall:approve:" + id }, { text: "✖ Cancel", callback_data: "pcall:reject:" + id }]] } }).catch(() => {});
  }
  return { ok: true, status: "awaiting_approval", channel, contact: c.name, note: "The " + (channel === "telegram" ? "Telegram voice message" : "call") + " is waiting for the owner's approval. Tell the owner it goes out as soon as they approve; do not say it was already sent." };
}
function contactIntro(book, c, channel = "phone") {
  return "Hi " + c.name + ", this is the Secretary, an AI assistant " + (channel === "telegram" ? "sending a message" : "calling") + " on behalf of " + (book.ownerName || "the office owner") + ".";
}
async function sendContactVoice(env, row) {
  const book = await phoneContacts(env);
  const c = book.contacts.find(x => x.id === row.contact_id);
  if (!c?.telegramChatId) throw new Error("This contact's Telegram is no longer linked.");
  const owner = book.ownerName || "the office owner";
  const script = contactIntro(book, c, "telegram") + " " + row.message + " You can reply here with a text or a voice message, and I'll pass it on to " + owner + ".";
  const audio = await speakReply(env, row.agent_id, script, { format: "voice-note" });
  await telegramSendAudio(env, c.telegramChatId, row.agent_id, audio);
  await telegramApi("sendMessage", env, { chat_id: c.telegramChatId, text: "💬 " + script }).catch(() => {});
}
async function contactToken(env, id) { return (await hmac(env.TWILIO_AUTH_TOKEN, "offic8-contact-call:" + id)).slice(0, 24); }
async function placeContactCall(env, row) {
  const origin = await publicOrigin(env);
  if (!origin) throw new Error("The app's public address is not known yet: open OFFIC8 once, then try again.");
  const book = await phoneContacts(env);
  const c = book.contacts.find(x => x.id === row.contact_id);
  if (!c || !sameNumber(c.phone, row.phone)) throw new Error("This contact was removed or its number changed. Ask again.");
  const owner = book.ownerName || "the office owner";
  const k = await contactToken(env, row.id);
  let twiml;
  if (env.LIVE_CALL && (await liveSettings(env)).enabled) twiml = await liveStreamTwiml(env, origin, "contact", row.id);
  else {
  const script = contactIntro(book, c) + " " + row.message + " If you'd like to reply, please answer after this message and I'll pass it on to " + owner + ".";
  const audio = await speakReply(env, row.agent_id, script, { format: "phone" });
  await env.BUCKET.put("phone-audio/" + row.id, audio.bytes, { httpMetadata: { contentType: audio.type }, customMetadata: { agent: row.agent_id, contact: c.id } });
  const voice = await phoneVoice(env, row.agent_id);
  const turn = origin + "/api/phone/contact-turn?id=" + row.id + "&k=" + k;
  twiml = "<Response><Play>" + xmlEsc(origin + "/api/phone/audio/" + row.id) + '</Play><Gather input="speech" speechTimeout="auto" timeout="7" language="' + xmlEsc(book.replyLanguage) + '" action="' + xmlEsc(turn) + '" method="POST"></Gather><Say voice="' + voice + '">Okay, I will let ' + xmlEsc(owner) + " know. Goodbye!</Say></Response>";
  }
  const res = await fetch("https://api.twilio.com/2010-04-01/Accounts/" + encodeURIComponent(env.TWILIO_ACCOUNT_SID) + "/Calls.json", {
    method: "POST", signal: AbortSignal.timeout(20000),
    headers: { authorization: "Basic " + btoa(env.TWILIO_ACCOUNT_SID + ":" + env.TWILIO_AUTH_TOKEN), "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ To: c.phone, From: env.TWILIO_FROM_NUMBER, Twiml: twiml, Timeout: "30", StatusCallback: origin + "/api/phone/contact-status?id=" + row.id + "&k=" + k, StatusCallbackMethod: "POST" })
  });
  const d = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error("Twilio: " + String(d.message || res.status).replace(/\+?\d[\d\s-]{6,}(\d{3})\b/g, "+•••••••$1").slice(0, 200));
  return d.sid;
}
async function decideContactCall(env, id, approve) {
  await ensureContactCalls(env);
  const row = await env.DB.prepare("SELECT * FROM offic8_contact_calls WHERE id=?").bind(id).first();
  if (!row) return { ok: false, error: "That call request no longer exists." };
  if (row.status !== "awaiting_approval") return { ok: false, error: "Already handled (" + row.status + ")." };
  const set = (status, extra = {}) => env.DB.prepare("UPDATE offic8_contact_calls SET status=?, detail=?, twilio_sid=?, updated_at=? WHERE id=?").bind(status, extra.detail || null, extra.sid || null, new Date().toISOString(), id).run();
  if (!approve) { await set("cancelled"); return { ok: true, status: "cancelled", contact: row.contact_name }; }
  const claim = await env.DB.prepare("UPDATE offic8_contact_calls SET status='calling', updated_at=? WHERE id=? AND status='awaiting_approval'").bind(new Date().toISOString(), id).run();
  if (!claim.meta?.changes) return { ok: false, error: "Already handled." };
  if (row.channel === "telegram") {
    try { await sendContactVoice(env, row); await set("sent"); await reportContactCall(env, row, "🎙 Voice message sent to " + row.contact_name + " on Telegram. Their reply will come to you here."); return { ok: true, status: "sent", contact: row.contact_name }; }
    catch (error) { const why = String(error.message || error).slice(0, 300); await set("failed", { detail: why }); return { ok: false, error: why, contact: row.contact_name }; }
  }
  try { const sid = await placeContactCall(env, row); await set("calling", { sid }); return { ok: true, status: "calling", contact: row.contact_name }; }
  catch (error) { const why = String(error.message || error).slice(0, 300); await set("failed", { detail: why }); return { ok: false, error: why, contact: row.contact_name }; }
}
async function reportContactCall(env, row, text) {
  await postMessage(env, { kind: "direct", members: ["you", row.agent_id], sender: row.agent_id, recipient: "you", text }).catch(() => {});
  await telegramSend(env, text).catch(() => {});
}
// Telegram messages from someone other than the owner: link an approved contact via invite code, or pass a
// linked contact's reply on to the owner. Contacts can never talk to the agents. Returns true when handled.
async function telegramContactMessage(env, u, msg, chatId, text, tg) {
  const raw = await getSetting(env, "phone-contacts", {}, true) || {};
  const list = Array.isArray(raw.contacts) ? raw.contacts : [];
  const owner = String(raw.ownerName || "").trim() || "the office owner";
  const invite = text.match(/^\/start\s+(c[a-z0-9]{10})$/);
  if (invite) {
    const inv = await getSetting(env, "contact-telegram-invite", {}, true) || {};
    const c = list.find(x => x.id === inv.contactId);
    if (!c || inv.code !== invite[1] || Date.now() > Number(inv.expires || 0)) { await telegramApi("sendMessage", env, { chat_id: chatId, text: "This invite link is wrong or expired. Please ask " + owner + " for a new one." }).catch(() => {}); return true; }
    c.telegramChatId = chatId;
    c.telegramName = [msg.chat.first_name, msg.chat.last_name].filter(Boolean).join(" ") || msg.chat.username || null;
    await putSetting(env, "phone-contacts", raw);
    await putSetting(env, "contact-telegram-invite", {});
    await telegramApi("sendMessage", env, { chat_id: chatId, text: "Hi " + c.name + "! 👋 You're now connected to " + owner + "'s office assistant. Messages from " + owner + "'s Secretary (an AI assistant) will arrive here, and anything you send here is passed on to " + owner + "." }).catch(() => {});
    if (tg.chatId) await telegramSend(env, "✅ " + c.name + " linked their Telegram" + (c.telegramName ? " (" + c.telegramName + ")" : "") + ". The Secretary can now send them voice messages (you approve each one).").catch(() => {});
    return true;
  }
  const c = list.find(x => String(x.telegramChatId) === String(chatId));
  if (!c) return false;
  const seen = await getSetting(env, "telegram-contact-last-update", 0, true);
  if (Number(u.update_id) <= Number(seen || 0)) return true;
  await putSetting(env, "telegram-contact-last-update", Number(u.update_id) || 0);
  if (/^\/start\b/.test(text)) { await telegramApi("sendMessage", env, { chat_id: chatId, text: "You're connected. Anything you send here goes to " + owner + "." }).catch(() => {}); return true; }
  if (tg.chatId) {
    await telegramSend(env, "💬 From " + c.name + (c.relation ? " (" + c.relation + ")" : "") + ":" + (text ? "\n" + text : "")).catch(() => {});
    if (!text || msg.voice || msg.audio || msg.photo || msg.video || msg.video_note || msg.document || msg.sticker) await telegramApi("copyMessage", env, { chat_id: tg.chatId, from_chat_id: chatId, message_id: msg.message_id }).catch(() => {});
  }
  await postMessage(env, { kind: "direct", members: ["you", "secretary"], sender: "secretary", recipient: "you", text: "💬 Telegram reply from " + c.name + ": " + (text || "(voice or media message — see Telegram)") }).catch(() => {});
  try { await ensureContactCalls(env); await env.DB.prepare("UPDATE offic8_contact_calls SET reply=?, status='answered', updated_at=? WHERE id=(SELECT id FROM offic8_contact_calls WHERE contact_id=? AND channel='telegram' AND status='sent' ORDER BY created_at DESC LIMIT 1)").bind(text || "(voice/media message)", new Date().toISOString(), c.id).run(); } catch {}
  await telegramApi("sendMessage", env, { chat_id: chatId, text: "✓ Passed on to " + owner + "." }).catch(() => {});
  return true;
}
async function contactPhoneApi(request, env, url) {
  const p = url.pathname;
  if ((p === "/api/phone/contact-turn" || p === "/api/phone/contact-status") && request.method === "POST") {
    if (!env.TWILIO_AUTH_TOKEN) return new Response("Not configured", { status: 404 });
    const form = await request.formData(), params = {};
    for (const [k, v] of form.entries()) params[k] = String(v);
    const id = String(url.searchParams.get("id") || "");
    if (!/^[0-9a-f-]{36}$/.test(id) || url.searchParams.get("k") !== await contactToken(env, id) || !await twilioValid(request, env, url, params)) return new Response("Forbidden", { status: 403 });
    await ensureContactCalls(env);
    const row = await env.DB.prepare("SELECT * FROM offic8_contact_calls WHERE id=?").bind(id).first();
    if (!row || !sameNumber(params.To, row.phone)) return new Response("Forbidden", { status: 403 });
    const now = new Date().toISOString();
    if (p === "/api/phone/contact-turn") {
      const heard = String(params.SpeechResult || "").trim().slice(0, 1000);
      const owner = (await phoneContacts(env)).ownerName || "the office owner", voice = await phoneVoice(env, row.agent_id);
      await env.DB.prepare("UPDATE offic8_contact_calls SET status='answered', reply=?, updated_at=? WHERE id=?").bind(heard || null, now, id).run();
      await reportContactCall(env, row, "📞 " + row.contact_name + " answered the call." + (heard ? "\n💬 Their reply: \"" + heard + "\"" : "\n(No spoken reply.)"));
      return twimlResponse('<Response><Say voice="' + voice + '">Thank you! I will pass that on to ' + xmlEsc(owner) + ". Have a nice day. Goodbye!</Say><Hangup/></Response>");
    }
    // Final call status: tell the owner if it was not answered.
    const st = String(params.CallStatus || "");
    if (row.status === "calling" && ["completed", "no-answer", "busy", "failed", "canceled"].includes(st)) {
      const status = st === "completed" ? "answered" : st;
      await env.DB.prepare("UPDATE offic8_contact_calls SET status=?, detail=?, updated_at=? WHERE id=?").bind(status, "Twilio: " + st, now, id).run();
      await reportContactCall(env, row, st === "completed" ? "📞 Call to " + row.contact_name + " finished (they didn't leave a spoken reply)." : "📞 Call to " + row.contact_name + " " + ({ "no-answer": "was not answered", busy: "was busy", failed: "failed", canceled: "was cancelled" }[st]) + ".");
    }
    return new Response("", { status: 204 });
  }
  if (p === "/api/phone/contacts") {
    const e = await adminRequired(request, env); if (e) return e;
    if (request.method === "GET") {
      const book = await phoneContacts(env);
      await ensureContactCalls(env);
      const calls = (await env.DB.prepare("SELECT id,agent_id,contact_name,message,status,reply,detail,created_at,channel FROM offic8_contact_calls ORDER BY created_at DESC LIMIT 20").all()).results || [];
      const live = await liveSettings(env);
      return json({ live: { enabled: live.enabled, available: Boolean(env.LIVE_CALL), model: live.model, maxMinutes: live.maxMinutes }, ownerName: book.ownerName, replyLanguage: book.replyLanguage, contacts: book.contacts.map(c => ({ id: c.id, name: c.name, relation: c.relation || "", notes: c.notes || "", phone: c.phone ? maskPhone(c.phone) : "", telegram: Boolean(c.telegramChatId), telegramName: c.telegramName || null })), calls, telegramBot: Boolean(env.TELEGRAM_BOT_TOKEN), twilio: Boolean(env.TWILIO_ACCOUNT_SID && env.TWILIO_AUTH_TOKEN && env.TWILIO_FROM_NUMBER) });
    }
    if (request.method === "PUT") {
      let b = {}; try { b = await request.json(); } catch {}
      const cur = await phoneContacts(env);
      const contacts = [];
      for (const c of (Array.isArray(b.contacts) ? b.contacts : []).slice(0, 25)) {
        const name = String(c.name || "").trim().slice(0, 60);
        const old = cur.contacts.find(x => x.id === c.id);
        const phone = c.phone && !/•/.test(c.phone) ? String(c.phone).replace(/[\s()-]/g, "") : (c.phone ? old?.phone : "") || "";
        if (!name) continue;
        if (phone && !/^\+\d{8,15}$/.test(phone)) return json({ error: name + ": the number must look like +639171234567 (plus sign, country code, no spaces), or leave it empty for Telegram only." }, 400);
        contacts.push({ id: old?.id || crypto.randomUUID(), name, relation: String(c.relation || "").trim().slice(0, 40), notes: String(c.notes ?? old?.notes ?? "").trim().slice(0, 1000), phone, ...(old?.telegramChatId ? { telegramChatId: old.telegramChatId, telegramName: old.telegramName || null } : {}) });
      }
      if (b.live && typeof b.live === "object") { const lv = await getSetting(env, "phone-live", {}, true) || {}; await putSetting(env, "phone-live", { ...lv, enabled: b.live.enabled !== false, maxMinutes: Math.max(1, Math.min(20, Number(b.live.maxMinutes ?? lv.maxMinutes) || 8)), ...(typeof b.live.model === "string" ? { model: b.live.model.trim().replace(/^models\//, "").slice(0, 120) } : {}) }); }
      await putSetting(env, "phone-contacts", { ownerName: String(b.ownerName ?? cur.ownerName).trim().slice(0, 60), replyLanguage: /^[a-z]{2,3}-[A-Z]{2}$/.test(String(b.replyLanguage || "")) ? b.replyLanguage : cur.replyLanguage, contacts });
      return json({ ok: true, count: contacts.length });
    }
  }
  const tl = p.match(/^\/api\/phone\/contacts\/([0-9a-f-]{36})\/telegram(-unlink)?$/);
  if (tl && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    if (!env.TELEGRAM_BOT_TOKEN) return json({ error: "Set up the Telegram bot first." }, 400);
    const raw = await getSetting(env, "phone-contacts", {}, true) || {};
    const c = (raw.contacts || []).find(x => x.id === tl[1]);
    if (!c) return json({ error: "Save the contact first." }, 404);
    if (tl[2]) { delete c.telegramChatId; delete c.telegramName; await putSetting(env, "phone-contacts", raw); return json({ ok: true }); }
    const me = await telegramApi("getMe", env);
    const code = "c" + Array.from(crypto.getRandomValues(new Uint8Array(10)), x => (x % 36).toString(36)).join("");
    await putSetting(env, "contact-telegram-invite", { code, contactId: c.id, expires: Date.now() + 24 * 3600000 });
    await ensureTelegramCallbacks(env).catch(() => {});
    return json({ ok: true, link: "https://t.me/" + me.username + "?start=" + code, username: me.username, expiresHours: 24 });
  }
  const dm = p.match(/^\/api\/phone\/contact-calls\/([0-9a-f-]{36})\/(approve|reject)$/);
  if (dm && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    const r = await decideContactCall(env, dm[1], dm[2] === "approve");
    return json(r, r.ok ? 200 : 409);
  }
  return null;
}

// ---------- Google Drive pictures for posts ----------
// The owner's Drive folders are shared "anyone with the link", so OFFIC8 lists and downloads them without signing in.
// A picture is never used twice: it is "reserved" when picked, "used" once its post is published, and released if
// the post is rejected. (Moving it to the "used" folder needs a signed-in Google account, so OFFIC8 remembers instead.)
const DRIVE_IMG_RE = /\.(jpe?g|jfif|png|webp|gif|heic|heif)$/i;
function driveFolderId(v) { const s = String(v || "").trim(); const m = s.match(/folders\/([\w-]{10,})/) || s.match(/[?&]id=([\w-]{10,})/) || s.match(/^([\w-]{10,})$/); return m ? m[1] : ""; }
async function driveTables(env) {
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_drive_used (file_id TEXT PRIMARY KEY, name TEXT, folder TEXT, status TEXT NOT NULL, work_url TEXT, content_id TEXT, at TEXT NOT NULL)").run();
}
// How Drive picture posts are captioned (the owner's choice; change it with drive_daily_post caption_style).
const DRIVE_CAPTION_STYLE = "A short, warm 'good day' caption (one or two lines) that fits what is in the picture, then 3-5 hashtags. Nothing else: no sales pitch, no call to action, no 'message us', 'drop by', 'reserve' or 'visit us', no workspace or business promotion, no address, phone or placeholders like [confirm ...]. This overrides the brand profile's call-to-action advice for these posts.";
async function drivePostSettings(env) { return { source: "", used: "", time: "07:00", enabled: false, agent: "social", page: "", style: DRIVE_CAPTION_STYLE, ...(await getSetting(env, "drive-post", {}, true) || {}) }; }
const htmlText = s => String(s || "").replace(/&amp;/g, "&").replace(/&#39;|&#x27;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").trim();
async function driveListFolder(folderId) {
  const res = await fetch("https://drive.google.com/embeddedfolderview?id=" + encodeURIComponent(folderId), { headers: { "user-agent": "Mozilla/5.0 (OFFIC8)", "accept-language": "en" }, signal: AbortSignal.timeout(20000) });
  if (!res.ok) throw new Error("Google Drive did not open the folder (HTTP " + res.status + "). Is it shared as 'Anyone with the link'?");
  const html = await res.text(), out = [];
  for (const m of html.matchAll(/<div class="flip-entry" id="entry-([\w-]+)"[\s\S]*?<a href="([^"]*)"[\s\S]*?<div class="flip-entry-title">([^<]*)<\/div>/g)) {
    const isFolder = /\/folders\//.test(m[2]);
    out.push({ id: m[1], name: htmlText(m[3]), folder: isFolder });
  }
  if (!out.length && /ServiceLogin|accounts\.google\.com/.test(html)) throw new Error("The folder is private. Share it as 'Anyone with the link' (Viewer is enough).");
  return out;
}
async function driveDownload(id) {
  const res = await fetch("https://drive.usercontent.google.com/download?id=" + encodeURIComponent(id) + "&export=download&confirm=t", { headers: { "user-agent": "Mozilla/5.0 (OFFIC8)" }, signal: AbortSignal.timeout(60000) });
  const type = (res.headers.get("content-type") || "").split(";")[0];
  if (!res.ok || /text\/html/.test(type)) throw new Error("Could not download the file from Google Drive (HTTP " + res.status + ").");
  const bytes = new Uint8Array(await res.arrayBuffer());
  if (bytes.byteLength > 30 * 1024 * 1024) throw new Error("The file is too large (over 30 MB).");
  return { bytes, type };
}
async function driveFiles(env, folder) {
  const id = driveFolderId(folder) || driveFolderId((await drivePostSettings(env)).source);
  if (!id) return { ok: false, error: "Which Drive folder? Give its link." };
  await driveTables(env);
  const files = (await driveListFolder(id)).filter(f => !f.folder);
  const used = new Map(((await env.DB.prepare("SELECT file_id,status FROM offic8_drive_used").all()).results || []).map(r => [r.file_id, r.status]));
  return { ok: true, folder: id, files: files.map(f => ({ ...f, picture: DRIVE_IMG_RE.test(f.name), status: used.get(f.id) || "new" })) };
}
// Pick the next unused picture, save it to the agent's Files, and describe it so the caption fits.
async function drivePickImage(env, agent, args = {}) {
  const l = await driveFiles(env, args.folder);
  if (!l.ok) return l;
  const fresh = l.files.filter(f => f.picture && f.status === "new" && (!args.file_id || f.id === args.file_id)).sort((a, b) => a.name.localeCompare(b.name, "en", { numeric: true }));
  if (!fresh.length) return { ok: false, error: args.file_id ? "That file is not an unused picture in the folder." : "No unused pictures are left in the Drive folder (" + l.files.length + " files, all used or not pictures). Ask the owner to add more." };
  const f = fresh[0];
  const { bytes, type } = await driveDownload(f.id);
  const mime = /^image\//.test(type) ? type : /\.png$/i.test(f.name) ? "image/png" : /\.webp$/i.test(f.name) ? "image/webp" : "image/jpeg";
  const name = f.name.replace(/\.jfif$/i, ".jpg");
  const saved = await saveAgentFile(env, agent, bytes, name, mime);
  await env.DB.prepare("INSERT OR REPLACE INTO offic8_drive_used (file_id,name,folder,status,work_url,at) VALUES (?,?,?,?,?,?)").bind(f.id, f.name, l.folder, "reserved", saved.url, new Date().toISOString()).run();
  let description = "";
  try { description = String(await fileAsText(env, agent, bytes, name, mime) || "").slice(0, 1500); } catch {}
  return { ok: true, file_id: f.id, name: f.name, picture_link: saved.url, description, left_after_this: fresh.length - 1, caption_rules: (await drivePostSettings(env)).style, note: "Write the caption exactly by caption_rules (the owner's standing choice for Drive picture posts). " + "Use picture_link in media_urls when you submit the post. It is reserved now; it becomes 'used' when the post is published (and is freed again if the owner rejects the post)." };
}
async function driveMark(env, fileId, status) {
  await driveTables(env);
  const r = await env.DB.prepare("UPDATE offic8_drive_used SET status=?, at=? WHERE file_id=?").bind(status, new Date().toISOString(), fileId).run();
  return r.meta?.changes ? { ok: true } : { ok: false, error: "That file was never picked." };
}
// Called when a post is published or rejected: its Drive picture becomes used, or free again.
async function driveAfterDecision(env, row, published) {
  try {
    await driveTables(env);
    const media = String(row.media || "");
    const rows = (await env.DB.prepare("SELECT file_id,work_url FROM offic8_drive_used WHERE status='reserved'").all()).results || [];
    for (const r of rows) if (r.work_url && media.includes(r.work_url)) {
      if (published) await env.DB.prepare("UPDATE offic8_drive_used SET status='used', content_id=?, at=? WHERE file_id=?").bind(row.id, new Date().toISOString(), r.file_id).run();
      else {
        // Free it only if no other post still waiting or approved uses the same picture.
        const other = await env.DB.prepare("SELECT id FROM offic8_content WHERE id<>? AND status IN ('awaiting_approval','approved','changes_requested','pending') AND media LIKE ? LIMIT 1").bind(row.id, "%" + r.work_url + "%").first();
        if (!other) await env.DB.prepare("DELETE FROM offic8_drive_used WHERE file_id=?").bind(r.file_id).run();
      }
    }
  } catch (error) { console.error("drive mark failed", String(error?.message || error)); }
}
function driveTools(agent) {
  const tools = [
    { type: "function", function: { name: "drive_list_files", description: "List the files in a Google Drive folder the owner shared (default: their post-pictures folder), with which pictures are new, reserved or already used.", parameters: { type: "object", properties: { folder: { type: "string", description: "Folder link or ID. Leave out for the owner's post-pictures folder." } }, additionalProperties: false } } },
    { type: "function", function: { name: "drive_pick_image", description: "Take the next unused picture from the owner's Google Drive folder for a post: saves it to your Files, returns its link (for media_urls) and a description of what is in it. A picture is never used twice.", parameters: { type: "object", properties: { folder: { type: "string", description: "Folder link or ID. Leave out for the owner's post-pictures folder." }, file_id: { type: "string", description: "Optional: a specific file from drive_list_files." } }, additionalProperties: false } } },
    { type: "function", function: { name: "drive_mark_used", description: "Mark a Drive picture as used (never pick it again), or free it again.", parameters: { type: "object", properties: { file_id: { type: "string" }, used: { type: "boolean" } }, required: ["file_id"], additionalProperties: false } } }
  ];
  if (agent === "secretary") tools.push({ type: "function", function: { name: "drive_daily_post", description: "Set up (or stop) the daily picture post: every day before the post time, the Social Media agent picks the next unused picture from the Drive folder, writes the caption and sends the post for the owner's approval, scheduled for that time on Facebook.", parameters: { type: "object", properties: {
    enabled: { type: "boolean" }, caption_style: { type: "string", description: "Optional: how the captions should be written (the owner's words). Leave out to keep the current style." }, source_folder: { type: "string", description: "Drive folder link with the pictures." }, used_folder: { type: "string", description: "Optional Drive folder link for used pictures (noted; OFFIC8 remembers used pictures itself)." },
    time: { type: "string", description: "Post time, Philippine time, HH:MM (24-hour), e.g. 07:00." } }, required: ["enabled"], additionalProperties: false } } });
  return tools;
}
const DRIVE_TOOL_NAMES = new Set(["drive_list_files", "drive_pick_image", "drive_mark_used", "drive_daily_post"]);
async function driveToolCall(env, agent, name, args) {
  try {
    if (name === "drive_list_files") { const l = await driveFiles(env, args.folder); return l.ok ? { ...l, files: l.files.slice(0, 100) } : l; }
    if (name === "drive_pick_image") return await drivePickImage(env, agent, args);
    if (name === "drive_mark_used") return await (args.used === false ? env.DB.prepare("DELETE FROM offic8_drive_used WHERE file_id=?").bind(String(args.file_id)).run().then(() => ({ ok: true })) : driveMark(env, String(args.file_id), "used"));
    if (name === "drive_daily_post") {
      if (agent !== "secretary") return { ok: false, error: "Only the Secretary sets up the daily post." };
      const s = await drivePostSettings(env), time = String(args.time || s.time || "07:00").match(/^(\d{1,2}):(\d{2})$/);
      const next = { ...s, enabled: !!args.enabled, source: driveFolderId(args.source_folder) || s.source, used: driveFolderId(args.used_folder) || s.used, time: time ? time[1].padStart(2, "0") + ":" + time[2] : "07:00", style: String(args.caption_style || "").trim().slice(0, 1000) || s.style };
      if (next.enabled && !next.source) return { ok: false, error: "Give the Drive folder link with the pictures." };
      if (next.enabled) { const l = await driveFiles(env, next.source); if (!l.ok) return l; next.pictures_now = l.files.filter(f => f.picture && f.status === "new").length; }
      await putSetting(env, "drive-post", next);
      return { ok: true, daily_post: next, note: next.enabled ? "Every day about 2 hours before " + next.time + " the Social Media agent prepares the post and sends it for approval; once the owner approves and presses Publish, Facebook posts it at " + next.time + "." : "The daily post is off." };
    }
  } catch (error) { return { ok: false, error: String(error?.message || error).slice(0, 300) }; }
  return { ok: false, error: "Unknown tool." };
}
// Every minute (cron): about two hours before the post time, prepare today's picture post once.
async function runDailyDrivePost(env) {
  let s; try { s = await drivePostSettings(env); } catch { return; }
  if (!s.enabled || !s.source) return;
  const p = phParts(), [h, m] = s.time.split(":").map(Number), mins = p.hour * 60 + p.minute, at = h * 60 + m;
  if (s.lastPrepared === p.date || mins < at - 120 || mins >= at - 15) return;
  await putSetting(env, "drive-post", { ...s, lastPrepared: p.date });
  const when = p.date + "T" + s.time + ":00+08:00";
  const instructions = "Daily picture post for Facebook, to go out at " + s.time + " today (" + when + ").\n1. Call drive_pick_image (no arguments) to get the next unused picture from the owner's Drive folder.\n2. Write the caption for this picture exactly by these rules: " + s.style + "\n3. Call submit_for_approval with kind image, platform facebook, media_urls [the picture_link], scheduled_for \"" + when + "\".\nIf no unused pictures are left, say so plainly so the owner can add more.";
  await runSpecialistTask(env, AGENTS.has(s.agent) ? s.agent : "social", "Daily picture post for " + s.time, instructions, null, {}).catch(error => console.error("daily drive post failed", String(error?.message || error)));
}

// ---------- Android app downloads ----------
// The GitHub "Android APK" workflow uploads every main-branch build here. It proves who it is with GitHub's signed
// OIDC token for this repository's main branch (nothing secret is stored). /download/<app>.apk always serves the latest.
const APK_APPS = { secretary: "OFFIC8-Secretary.apk", office: "OFFIC8-Office.apk" };
const APK_REPO = "anzadrian01/offic8public";
let ghJwks = null;
function b64urlBytes(s) { s = String(s).replace(/-/g, "+").replace(/_/g, "/"); while (s.length % 4) s += "="; const bin = atob(s), out = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i); return out; }
async function verifyGithubBuild(token) {
  const [h, p, s] = String(token || "").split(".");
  if (!h || !p || !s) throw new Error("No build token.");
  const head = JSON.parse(new TextDecoder().decode(b64urlBytes(h))), c = JSON.parse(new TextDecoder().decode(b64urlBytes(p)));
  if (head.alg !== "RS256") throw new Error("Unexpected token type.");
  if (!ghJwks || Date.now() - ghJwks.at > 3600000 || !ghJwks.keys.some(k => k.kid === head.kid)) ghJwks = { at: Date.now(), keys: (await (await fetch("https://token.actions.githubusercontent.com/.well-known/jwks")).json()).keys || [] };
  const jwk = ghJwks.keys.find(k => k.kid === head.kid);
  if (!jwk) throw new Error("Unknown signing key.");
  const key = await crypto.subtle.importKey("jwk", { kty: "RSA", n: jwk.n, e: jwk.e, alg: "RS256", ext: true }, { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["verify"]);
  if (!await crypto.subtle.verify("RSASSA-PKCS1-v1_5", key, b64urlBytes(s), new TextEncoder().encode(h + "." + p))) throw new Error("Bad signature.");
  const now = Date.now() / 1000;
  if (c.iss !== "https://token.actions.githubusercontent.com" || c.aud !== "offic8-apk" || !(c.exp > now) || c.repository !== APK_REPO || c.ref !== "refs/heads/main") throw new Error("This build may not publish the app.");
  return c;
}
async function apkApi(request, env, url) {
  const up = url.pathname.match(/^\/api\/apk\/(secretary|office)$/);
  if (up && request.method === "PUT") {
    let c; try { c = await verifyGithubBuild((request.headers.get("authorization") || "").replace(/^Bearer\s+/i, "")); } catch (error) { return json({ error: String(error.message || error) }, 401); }
    const bytes = await request.arrayBuffer();
    if (bytes.byteLength < 100000 || bytes.byteLength > 90 * 1024 * 1024) return json({ error: "That is not an app file." }, 400);
    const head = new Uint8Array(bytes.slice(0, 2));
    if (head[0] !== 0x50 || head[1] !== 0x4b) return json({ error: "That is not an app file." }, 400);
    await env.BUCKET.put("apk/" + up[1] + ".apk", bytes, { httpMetadata: { contentType: "application/vnd.android.package-archive" }, customMetadata: { commit: String(c.sha || "").slice(0, 40), run: String(c.run_id || ""), at: new Date().toISOString() } });
    return json({ ok: true, url: url.origin + "/download/" + up[1] + ".apk", size: bytes.byteLength });
  }
  const dl = url.pathname.match(/^\/download\/(secretary|office)(?:\.apk)?$/);
  if (dl && (request.method === "GET" || request.method === "HEAD")) {
    const o = await env.BUCKET.get("apk/" + dl[1] + ".apk");
    if (!o) return json({ error: "Not built yet." }, 404);
    return new Response(request.method === "HEAD" ? null : o.body, { headers: { "content-type": "application/vnd.android.package-archive", "content-disposition": 'attachment; filename="' + APK_APPS[dl[1]] + '"', "content-length": String(o.size), "cache-control": "no-store", "x-build-commit": o.customMetadata?.commit || "", "x-built-at": o.customMetadata?.at || "" } });
  }
  return null;
}

// ---------- Phone app (/m): alarms, in-app calls, reminders and notes ----------
// The OFFIC8 Secretary APK rings the phone itself (Android alarm + full-screen ring screen). The server keeps the list;
// the app syncs it (on open, after each reply, and every ~15 minutes in the background). Anything due that never
// reached a phone is sent as a Telegram voice message instead.
const ALARM_KINDS = new Set(["alarm", "call"]);
const ALARM_REPEATS = new Set(["", "daily", "weekdays"]);
async function alarmTables(env) {
  await env.DB.batch([
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_alarms (id TEXT PRIMARY KEY, thread TEXT NOT NULL, kind TEXT NOT NULL, at TEXT NOT NULL, label TEXT, agenda INTEGER DEFAULT 0, repeat TEXT DEFAULT '', status TEXT DEFAULT 'on', synced_at TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL)"),
    env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_alarms_thread ON offic8_alarms(thread, status)"),
    env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_notes (id TEXT PRIMARY KEY, thread TEXT NOT NULL, text TEXT NOT NULL, created_at TEXT NOT NULL)")
  ]);
}
// "2026-12-06 07:30" (Philippine time), "07:30" (next time it comes), ISO, or minutes from now.
function alarmTime(at, inMinutes, now = Date.now()) {
  const mins = Number(inMinutes);
  if (Number.isFinite(mins) && mins > 0) return new Date(now + Math.min(60 * 24 * 60, mins) * 60000);
  const s = String(at || "").trim();
  if (!s) return null;
  let m = s.match(/^(\d{4}-\d{2}-\d{2})[ T](\d{1,2}):(\d{2})/);
  if (m && !/[zZ]|[+-]\d{2}:?\d{2}$/.test(s)) return new Date(m[1] + "T" + m[2].padStart(2, "0") + ":" + m[3] + ":00+08:00");
  m = s.match(/^(\d{1,2}):(\d{2})\s*([ap]\.?m\.?)?$/i);
  if (m) {
    let h = Number(m[1]) % 24; const ap = (m[3] || "").toLowerCase();
    if (ap.startsWith("p") && h < 12) h += 12; if (ap.startsWith("a") && h === 12) h = 0;
    let d = new Date(phParts(new Date(now)).date + "T" + String(h).padStart(2, "0") + ":" + m[2] + ":00+08:00");
    if (d.getTime() <= now) d = new Date(d.getTime() + 86400000);
    return d;
  }
  const d = new Date(s);
  return isNaN(d) ? null : d;
}
// The next ring of a repeating alarm after `now` (weekdays = Monday to Friday, Philippine time).
function alarmNext(iso, repeat, now = Date.now()) {
  let t = new Date(iso).getTime();
  if (!repeat || !Number.isFinite(t)) return null;
  for (let i = 0; i < 400 && (t <= now || (repeat === "weekdays" && [0, 6].includes(new Date(t + 8 * 3600000).getUTCDay()))); i++) t += 86400000;
  return new Date(t).toISOString();
}
function alarmView(r) {
  const at = new Date(r.at);
  return { id: r.id, kind: r.kind, at: r.at, at_ms: at.getTime(), when: at.toLocaleString("en-PH", { timeZone: PH_TZ, weekday: "short", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }), label: r.label || "", agenda: !!r.agenda, repeat: r.repeat || "", status: r.status };
}
async function addAlarm(env, thread, a) {
  await alarmTables(env);
  const kind = ALARM_KINDS.has(a.kind) ? a.kind : "call", repeat = ALARM_REPEATS.has(a.repeat || "") ? (a.repeat || "") : "";
  const at = alarmTime(a.at, a.in_minutes);
  if (!at) return { ok: false, error: "Give a time: 'YYYY-MM-DD HH:MM' (Philippine time), 'HH:MM', or in_minutes." };
  if (at.getTime() < Date.now() - 60000 && !repeat) return { ok: false, error: "That time has already passed." };
  const id = crypto.randomUUID(), now = new Date().toISOString();
  await env.DB.prepare("INSERT INTO offic8_alarms (id,thread,kind,at,label,agenda,repeat,status,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?,?)").bind(id, thread, kind, at.toISOString(), String(a.label || "").slice(0, 300), a.agenda ? 1 : 0, repeat, "on", now, now).run();
  return { ok: true, alarm: alarmView({ id, kind, at: at.toISOString(), label: a.label, agenda: a.agenda, repeat, status: "on" }) };
}
async function listAlarms(env, thread) {
  await alarmTables(env);
  return ((await env.DB.prepare("SELECT * FROM offic8_alarms WHERE thread=? AND status='on' ORDER BY at").bind(thread).all()).results || []).map(alarmView);
}
// The phone thread the alarms go to when they are set from Telegram or the office: the last phone with the app.
async function alarmThread(env, portableThread) {
  if (portableThread) return portableThread;
  const s = await getSetting(env, "m-app-thread", null, true);
  return s?.thread && PORTABLE_THREAD_RE.test(s.thread) ? s.thread : "";
}
async function alarmsApi(request, env, url) {
  const thread = url.searchParams.get("thread") || "";
  if (!PORTABLE_THREAD_RE.test(thread)) return json({ error: "A phone thread is required." }, 400);
  await alarmTables(env);
  const m = url.pathname.match(/^\/api\/m\/(alarms|notes)(?:\/([0-9a-f-]{36}))?$/);
  if (!m) return json({ error: "Not found." }, 404);
  let b = {}; if (request.method === "POST" || request.method === "PATCH") { try { b = await request.json(); } catch {} }
  if (m[1] === "notes") {
    if (request.method === "GET") return json(((await env.DB.prepare("SELECT id,text,created_at FROM offic8_notes WHERE thread=? ORDER BY created_at DESC LIMIT 200").bind(thread).all()).results || []));
    if (request.method === "POST" && !m[2]) { const text = String(b.text || "").trim().slice(0, 4000); if (!text) return json({ error: "Write something first." }, 400); const id = crypto.randomUUID(); await env.DB.prepare("INSERT INTO offic8_notes (id,thread,text,created_at) VALUES (?,?,?,?)").bind(id, thread, text, new Date().toISOString()).run(); return json({ ok: true, id }); }
    if (request.method === "DELETE" && m[2]) { await env.DB.prepare("DELETE FROM offic8_notes WHERE id=? AND thread=?").bind(m[2], thread).run(); return json({ ok: true }); }
    return json({ error: "Method not allowed." }, 405);
  }
  if (request.method === "GET" && !m[2]) {
    const list = await listAlarms(env, thread);
    // The installed app (not a browser tab) takes over ringing these, and becomes the phone that alarms set elsewhere go to.
    if (url.searchParams.get("device") === "app") {
      const now = new Date().toISOString();
      await env.DB.prepare("UPDATE offic8_alarms SET synced_at=? WHERE thread=? AND status='on'").bind(now, thread).run();
      await putSetting(env, "m-app-thread", { thread, at: now }).catch(() => {});
    }
    return json(list);
  }
  if (request.method === "POST" && !m[2]) { const r = await addAlarm(env, thread, b); return json(r, r.ok ? 200 : 400); }
  if (request.method === "DELETE" && m[2]) { await env.DB.prepare("UPDATE offic8_alarms SET status='off', updated_at=? WHERE id=? AND thread=?").bind(new Date().toISOString(), m[2], thread).run(); return json({ ok: true }); }
  return json({ error: "Method not allowed." }, 405);
}
// Every minute: alarms that came due. Synced ones rang on the phone; the rest go to Telegram as a voice message.
async function runDueAlarms(env) {
  try { await alarmTables(env); } catch { return; }
  const now = Date.now();
  const due = (await env.DB.prepare("SELECT * FROM offic8_alarms WHERE status='on' AND at<=? ORDER BY at LIMIT 10").bind(new Date(now).toISOString()).all()).results || [];
  for (const a of due) {
    const next = alarmNext(a.at, a.repeat, now);
    const claim = await env.DB.prepare("UPDATE offic8_alarms SET status=?, at=?, updated_at=? WHERE id=? AND status='on' AND at=?").bind(next ? "on" : "done", next || a.at, new Date().toISOString(), a.id, a.at).run();
    if (!claim.meta?.changes) continue;
    if (a.synced_at || now - new Date(a.at).getTime() > 30 * 60000) continue;
    const what = a.kind === "alarm" ? "⏰ " + (a.label || "Wake-up alarm") : "📞 " + (a.label || "Your scheduled call");
    await callUser(env, "secretary", { message: (a.kind === "alarm" ? "Good morning, boss! It's time to wake up. " : "Hi boss, it's your Secretary calling. ") + (a.label ? "This is about: " + a.label + "." : ""), via: "telegram" })
      .then(() => telegramSend(env, what + " (the phone app was not reachable, so it came here)").catch(() => {}))
      .catch(error => console.error("alarm fallback failed", String(error?.message || error)));
  }
}
// What the Secretary reads out when a call is answered with "tell me my agenda".
async function agendaText(env, thread) {
  const out = [], today = phParts().date;
  try {
    const al = (await listAlarms(env, thread)).filter(a => phParts(new Date(a.at)).date === today);
    if (al.length) out.push("Today's alarms and calls: " + al.map(a => a.when.split(", ").pop() + " " + (a.label || a.kind)).join("; "));
  } catch {}
  try {
    const notes = ((await env.DB.prepare("SELECT text FROM offic8_notes WHERE thread=? ORDER BY created_at DESC LIMIT 8").bind(thread).all()).results || []).map(r => r.text.slice(0, 200));
    if (notes.length) out.push("The owner's notes: " + notes.join(" | "));
  } catch {}
  try {
    const t = ((await env.DB.prepare("SELECT agent_id,title,status FROM offic8_tasks WHERE status NOT IN ('completed','failed','cancelled') ORDER BY created_at DESC LIMIT 8").all()).results || []);
    if (t.length) out.push("Open tasks: " + t.map(x => x.title + " (" + agentName(x.agent_id) + ", " + x.status + ")").join("; "));
  } catch {}
  try {
    const c = await env.DB.prepare("SELECT COUNT(*) n FROM offic8_content WHERE status IN ('pending','awaiting_approval','review')").first();
    if (c?.n) out.push(c.n + " item(s) waiting for the owner's approval.");
  } catch {}
  return out.length ? out.join("\n") : "Nothing is scheduled today, no notes and no open tasks.";
}
const portableAlarmNote = () => "\n\nPHONE APP: You can ring the owner's phone with set_alarm (in-app calls they swipe to answer, wake-up alarms, reminders) and keep notes with add_note. 'Call me in/at…' = set_alarm kind call; 'wake me up at…' = kind alarm. Philippine time now: " + new Date().toLocaleString("en-PH", { timeZone: PH_TZ, weekday: "long", year: "numeric", month: "long", day: "numeric", hour: "numeric", minute: "2-digit" }) + ".";
const CALL_STYLE = "\n\nCHANNEL: This is a live, hands-free voice call in the OFFIC8 phone app. Everything you write is spoken aloud. Answer like a person on the phone: one to three short, warm sentences, plain words, no markdown, lists, links or emojis. Ask at most one question. If the owner says goodbye, say a short goodbye.";
function alarmTools() {
  return [
    { type: "function", function: { name: "set_alarm", description: "Ring the owner's phone (the OFFIC8 Secretary app) at a time. kind 'call' = an in-app call from you (they swipe to answer, then you talk hands-free) — use it for 'call me at/in…' and reminders ('remind me at 3 to…'). kind 'alarm' = a wake-up alarm with your looping voice until they press Stop — use it for 'wake me up at…'. Set agenda true when they want you to tell them their agenda (schedule, notes, open tasks) when they answer.", parameters: { type: "object", properties: {
      kind: { type: "string", enum: ["call", "alarm"] },
      at: { type: "string", description: "Philippine time, 'YYYY-MM-DD HH:MM' (24-hour) or 'HH:MM' for the next time it comes. Leave out when using in_minutes." },
      in_minutes: { type: "number", description: "Minutes from now, e.g. 15 for 'call me in 15 minutes'." },
      label: { type: "string", description: "What it is about, shown on the ring screen and said when they answer, e.g. 'Meeting with the supplier at 10'." },
      agenda: { type: "boolean" }, repeat: { type: "string", enum: ["", "daily", "weekdays"] } }, required: ["kind"], additionalProperties: false } } },
    { type: "function", function: { name: "list_alarms", description: "List the owner's upcoming alarms, calls and reminders on their phone.", parameters: { type: "object", properties: {}, additionalProperties: false } } },
    { type: "function", function: { name: "cancel_alarm", description: "Cancel an alarm, call or reminder by its id (from list_alarms).", parameters: { type: "object", properties: { id: { type: "string" } }, required: ["id"], additionalProperties: false } } },
    { type: "function", function: { name: "add_note", description: "Save a note for the owner (shown under Notes in the phone app's ⏰ panel; read back in their agenda).", parameters: { type: "object", properties: { text: { type: "string" } }, required: ["text"], additionalProperties: false } } },
    { type: "function", function: { name: "list_notes", description: "Read the owner's saved notes.", parameters: { type: "object", properties: {}, additionalProperties: false } } }
  ];
}
const ALARM_TOOL_NAMES = new Set(["set_alarm", "list_alarms", "cancel_alarm", "add_note", "list_notes"]);
async function alarmToolCall(env, name, args, portableThread) {
  const thread = await alarmThread(env, portableThread);
  if (!thread) return { ok: false, error: "The owner has not opened the OFFIC8 Secretary phone app yet, so there is no phone to ring. Ask them to install and open it once." };
  await alarmTables(env);
  if (name === "set_alarm") {
    const r = await addAlarm(env, thread, args || {});
    return r.ok ? { ...r, note: "Saved. Tell the owner the time (" + r.alarm.when + "). The phone app rings at that time" + (portableThread ? "" : " if it has synced by then (opening the app syncs it at once); otherwise it arrives as a Telegram voice message") + "." } : r;
  }
  if (name === "list_alarms") return { ok: true, alarms: await listAlarms(env, thread), now: new Date().toLocaleString("en-PH", { timeZone: PH_TZ }) };
  if (name === "cancel_alarm") { const r = await env.DB.prepare("UPDATE offic8_alarms SET status='off', updated_at=? WHERE id=? AND thread=? AND status='on'").bind(new Date().toISOString(), String(args?.id || ""), thread).run(); return r.meta?.changes ? { ok: true } : { ok: false, error: "No such upcoming alarm." }; }
  if (name === "add_note") { const text = String(args?.text || "").trim().slice(0, 4000); if (!text) return { ok: false, error: "The note is empty." }; await env.DB.prepare("INSERT INTO offic8_notes (id,thread,text,created_at) VALUES (?,?,?,?)").bind(crypto.randomUUID(), thread, text, new Date().toISOString()).run(); return { ok: true }; }
  if (name === "list_notes") return { ok: true, notes: ((await env.DB.prepare("SELECT text,created_at FROM offic8_notes WHERE thread=? ORDER BY created_at DESC LIMIT 30").bind(thread).all()).results || []) };
  return { ok: false, error: "Unknown tool." };
}

// Place calls that were scheduled for later (runs every minute from the cron trigger).
async function runDueCalls(env) {
  await loadAgents(env);
  await ensureTables(env);
  const due = (await env.DB.prepare("SELECT * FROM offic8_calls WHERE status='pending' AND due_at<=? ORDER BY due_at LIMIT 5").bind(new Date().toISOString()).all()).results || [];
  for (const c of due) {
    const claim = await env.DB.prepare("UPDATE offic8_calls SET status='calling' WHERE id=? AND status='pending'").bind(c.id).run();
    if (!claim.meta?.changes) continue; // another run took it
    try { const r = await callUser(env, c.agent_id, { message: c.message }); await env.DB.prepare("UPDATE offic8_calls SET status=?, detail=? WHERE id=?").bind(r.ok ? "done" : "failed", r.ok ? (r.phone_error ? "phone failed, sent on Telegram: " + r.phone_error : (r.call ? "phone call " + r.call : null)) : String(r.error || "").slice(0, 300), c.id).run(); }
    catch (error) { await env.DB.prepare("UPDATE offic8_calls SET status='failed', detail=? WHERE id=?").bind(String(error.message || error).slice(0, 300), c.id).run(); }
  }
  await runDueAlarms(env);
  await runDailyDrivePost(env);
}
function submitTool() {
  return { type: "function", function: { name: "submit_for_approval", description: "Send finished public content (social post, image, video, audio, website page) for the mandatory Inspector check and the owner's approval. Nothing is published by this tool; only the owner can publish after approving. Returns the Inspector's verdict.", parameters: { type: "object", properties: {
    kind: { type: "string", enum: CONTENT_KINDS }, platform: { type: "string", enum: CONTENT_PLATFORMS },
    title: { type: "string", description: "Short internal title." },
    body: { type: "string", description: "The caption/post text, the audio script, or for websites the complete single-file HTML page." },
    hashtags: { type: "array", items: { type: "string" } },
    media_urls: { type: "array", items: { type: "string" }, description: "OFFIC8 file links (/api/work-files/...) of the images, videos or audio to publish." },
    alt_text: { type: "string", description: "Alt text or a one-line description of the media." },
    scheduled_for: { type: "string", description: "Intended date/time. For Facebook use ISO with Philippine offset, e.g. 2026-12-06T08:00:00+08:00: after the owner approves and presses Publish, Facebook schedules it for that time (10 minutes to 30 days ahead)." },
    facebook_pages: { type: "array", items: { type: "string" }, description: "Facebook Page IDs to post to (from facebook_pages). Several = cross-post. Empty = the main page." },
    share_url: { type: "string", description: "To share another page's post: its public link (it is shared with credit, not copied)." },
    series: { type: "string", description: "Series name and episode, e.g. 'How we built OFFIC8 · Part 3'." },
    revise_of: { type: "string", description: "To fix an item the Inspector sent back: its content_id. Everything you leave out (pictures, Pages, link, timing, title) is kept from it; send only what you change." }
  }, required: [], additionalProperties: false } } };
}
function readSkillTool(agent) {
  const ids = [...skillsFor(agent).map(s => s.id), "brand-profile"];
  return { type: "function", function: { name: "read_skill", description: "Open one of your assigned skills (full instructions) before doing that kind of work. \"brand-profile\" is the owner's full brand profile.", parameters: { type: "object", properties: { skill_id: { type: "string", enum: ids } }, required: ["skill_id"], additionalProperties: false } } };
}
async function contentHash(item) {
  const parts = [item.kind, item.platform, item.title, item.body, item.hashtags || "[]", item.media || "[]", item.alt_text || ""];
  const extra = typeof item.extra === "string" ? item.extra : item.extra ? JSON.stringify(item.extra) : "";
  if (extra) parts.push(extra); // target pages, shared link and series are part of what gets approved
  const src = JSON.stringify(parts);
  return b64(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(src)));
}
function contentRow(r) {
  const p = v => { try { return JSON.parse(v || "null"); } catch { return null; } };
  return { ...r, hashtags: p(r.hashtags) || [], media: p(r.media) || [], inspection: p(r.inspection), publish_result: p(r.publish_result), extra: p(r.extra) || {} };
}
async function brandContext(env) {
  const [hub, learning] = await Promise.all([hubBrandGuide(env), getSetting(env, "learning-settings", {})]);
  const own = String(learning?.brandGuide || "").trim();
  return "HUB BRAND GUIDE:\n" + hub.slice(0, 4000) + (own ? "\n\nOWNER'S BRAND DETAILS (these win over the hub guide):\n" + own.slice(0, 3000) : "\n\nOWNER'S BRAND DETAILS: not set yet.") + "\n\n" + OFFIC8_EMAIL_NOTE;
}
async function submitContent(env, agent, args) {
  await ensureTables(env);
  // Fixing an item the Inspector sent back: keep everything the agent does not change (pictures, Pages, link, timing).
  if (args.revise_of) {
    const prev = await env.DB.prepare("SELECT * FROM offic8_content WHERE id=?").bind(String(args.revise_of)).first();
    if (!prev) return { ok: false, error: "revise_of: there is no submission with that content_id." };
    const p = contentRow(prev);
    const given = Object.fromEntries(Object.entries(args).filter(([k, v]) => k !== "revise_of" && v !== undefined && v !== null && v !== "" && !(Array.isArray(v) && !v.length)));
    args = { kind: p.kind, platform: p.platform, title: p.title, body: p.body, hashtags: p.hashtags, media_urls: p.media, alt_text: p.alt_text, scheduled_for: p.scheduled_for, series: p.extra?.series, share_url: p.extra?.share_url, facebook_pages: p.extra?.pages, ...given };
  }
  const kind = CONTENT_KINDS.includes(args.kind) ? args.kind : "other";
  const platform = CONTENT_PLATFORMS.includes(args.platform) ? args.platform : (kind === "website" ? "website" : "other");
  const title = String(args.title || "").trim().slice(0, 180), body = String(args.body || "").trim().slice(0, kind === "website" ? 200000 : 20000);
  if (!title || !body) return { ok: false, error: "A title and the content body are required." };
  const media = (Array.isArray(args.media_urls) ? args.media_urls : []).map(String).filter(u => /^\/api\/work-files\/[a-z0-9_-]+\/[0-9a-f-]{36}$/i.test(u)).slice(0, 10);
  const badMedia = (Array.isArray(args.media_urls) ? args.media_urls : []).length - media.length;
  const hashtags = (Array.isArray(args.hashtags) ? args.hashtags : []).map(h => String(h).trim()).filter(Boolean).slice(0, 30);
  if (platform === "facebook" && kind !== "website" && !media.length && !args.share_url && String(args.alt_text || "").trim()) return { ok: false, error: "You wrote alt text for a picture but attached none, so the post would go out without it. Attach it with media_urls (when fixing an item that was sent back, use revise_of: its content_id, which keeps its pictures), or leave alt_text empty for a text-only post." };
  const now = new Date().toISOString(), id = crypto.randomUUID();
  // Facebook extras: target pages (cross-posting), a shared link, a series label.
  const ex = {};
  if (platform === "facebook") {
    const known = await facebookPages(env).catch(() => []);
    const asked = (Array.isArray(args.facebook_pages) ? args.facebook_pages : []).map(String);
    const pages = known.filter(p => asked.includes(p.id) || asked.includes(p.name));
    if (asked.length && !pages.length) return { ok: false, error: "None of those Facebook Pages are connected. Use facebook_pages to see the list." };
    if (pages.length) { ex.pages = pages.map(p => p.id); ex.page_names = pages.map(p => p.name); }
  }
  if (args.share_url) { const u = String(args.share_url).trim(); if (!/^https:\/\/[^\s]+$/.test(u)) return { ok: false, error: "share_url must be a full https link." }; ex.share_url = u.slice(0, 500); }
  if (args.series) ex.series = String(args.series).slice(0, 120);
  const item = { kind, platform, title, body, hashtags: JSON.stringify(hashtags), media: JSON.stringify(media), alt_text: String(args.alt_text || "").slice(0, 1000), extra: Object.keys(ex).length ? JSON.stringify(ex) : null };
  await env.DB.prepare("INSERT INTO offic8_content (id,agent_id,kind,platform,title,body,hashtags,media,alt_text,scheduled_for,status,extra,created_at,updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)")
    .bind(id, agent, kind, platform, title, body, item.hashtags, item.media, item.alt_text, String(args.scheduled_for || "").slice(0, 60) || null, "inspecting", item.extra, now, now).run();
  const set = (fields) => { const keys = Object.keys(fields); return env.DB.prepare("UPDATE offic8_content SET " + keys.map(k => k + "=?").join(",") + ", updated_at=? WHERE id=?").bind(...keys.map(k => fields[k]), new Date().toISOString(), id).run(); };
  // 0) Secret scan: credentials and internal details never go public, whatever the models think.
  const leaks = secretScan([title, body, item.alt_text, hashtags.join(" ")].join("\n"));
  if (leaks.length) {
    const inspectionLeak = { verdict: "fail", score: 0, issues: leaks.map(x => ({ severity: "critical", where: "content", problem: "Looks like it contains " + x + ".", fix: "Remove it completely; never show credentials, internal links or IDs in public posts." })), summary: "Blocked by the secret scan before review.", at: new Date().toISOString() };
    await env.DB.prepare("UPDATE offic8_content SET status='changes_requested', inspection=?, updated_at=? WHERE id=?").bind(JSON.stringify(inspectionLeak), new Date().toISOString(), id).run();
    return { ok: true, content_id: id, status: "changes_requested", inspector: inspectionLeak, media_urls: media, message: "Blocked: it looks like it contains " + leaks.join(", ") + ". Remove that and submit again with revise_of: \"" + id + "\" (its pictures and Pages are kept)." };
  }
  // 1) Inspector check (mandatory; an Inspector failure blocks the item, it never skips the check)
  let inspection;
  try {
    const rubric = await learningFile(env, "skills/quality-check/SKILL.md").then(t => frontmatter(t).body).catch(() => "");
    const shown = kind === "website" ? body.slice(0, 60000) : body;
    const g = await agentJson(env, "inspector", "You are the OFFIC8 Inspector doing the mandatory quality check before content can go to the owner for approval.\n" + rubric + "\n\n" + await brandContext(env) + "\n\nOWNER'S STANDING RULE (overrides the guides above): a call to action is optional. Picture posts may be just a short good-day caption with hashtags, and that is the owner's preferred style for them (" + (await drivePostSettings(env).catch(() => ({}))).style + "). Never report a missing call to action as an issue.",
      "SUBMITTED BY: " + agentName(agent) + "\nKIND: " + kind + " · PLATFORM: " + platform + "\nTITLE: " + title + (args.scheduled_for ? "\nPLANNED FOR: " + args.scheduled_for : "") + "\nHASHTAGS: " + (hashtags.join(" ") || "none") + "\nMEDIA FILES: " + (media.length ? media.length + " attached (not viewable by you; check prompt/alt text/caption)" : "none") + (badMedia ? " (" + badMedia + " link(s) rejected: not OFFIC8 files)" : "") + "\nALT TEXT: " + (item.alt_text || "none") + (ex.page_names ? "\nFACEBOOK PAGES: " + ex.page_names.join(", ") : "") + (ex.share_url ? "\nSHARES THIS POST (with credit): " + ex.share_url : "") + (ex.series ? "\nSERIES: " + ex.series : "") + "\n\nCONTENT:\n" + shown + "\n\nAnswer with the JSON from the rubric: {\"verdict\":\"pass|fail\",\"score\":0-10,\"issues\":[{\"severity\":\"critical|major|minor\",\"where\":\"\",\"problem\":\"\",\"fix\":\"\"}],\"summary\":\"\"}. Severity: critical = false/unsupported claim, credential or private data, rights problem, broken or missing call to action; major = accessibility blocker, platform misfit, unconfirmed fact stated as fact; minor = style and wording.", 4000);
    const score = Math.max(0, Math.min(10, Number(g.json.score) || 0));
    const issues = (Array.isArray(g.json.issues) ? g.json.issues : []).slice(0, 20).map(x => ({ severity: ["critical", "major", "minor"].includes(String(x?.severity || "").toLowerCase()) ? String(x.severity).toLowerCase() : "major", where: String(x?.where || ""), problem: String(x?.problem || x || ""), fix: String(x?.fix || "") }));
    // Server-side rule: any critical or major issue fails the item, whatever verdict the model gave.
    const blocking = issues.filter(i => i.severity !== "minor");
    const pass = String(g.json.verdict || "").toLowerCase() === "pass" && score >= 7 && !blocking.length;
    inspection = { verdict: pass ? "pass" : "fail", score, issues, summary: String(g.json.summary || ""), model: g.model, at: new Date().toISOString() };
  } catch (error) {
    await set({ status: "inspection_error", inspection: JSON.stringify({ verdict: "error", error: String(error.message || error).slice(0, 300) }) });
    return { ok: false, content_id: id, status: "inspection_error", error: "The Inspector could not check this item, so it was not sent for approval: " + String(error.message || error).slice(0, 200) };
  }
  await postMessage(env, { kind: "pair", members: [agent, "inspector"], sender: "inspector", recipient: agent, text: (inspection.verdict === "pass" ? "✅ Quality check passed (" : "❌ Quality check failed (") + inspection.score + "/10): " + title + "\n\n" + inspection.summary + (inspection.issues.length ? "\n\n" + inspection.issues.map(i => "• [" + i.severity + "] " + [i.where, i.problem, i.fix && "Fix: " + i.fix].filter(Boolean).join(" — ")).join("\n") : "") }).catch(() => {});
  if (inspection.verdict !== "pass") {
    await set({ status: "changes_requested", inspection: JSON.stringify(inspection) });
    await rememberFeedback(env, agent, "inspector", "On '" + title.slice(0, 60) + "': " + (inspection.issues.filter(i => i.severity !== "minor").map(i => i.problem).join("; ") || inspection.summary).slice(0, 400));
    return { ok: true, content_id: id, status: "changes_requested", inspector: inspection, media_urls: media, message: "The Inspector asked for changes. Fix the issues and call submit_for_approval with revise_of: \"" + id + "\" plus only the fields you change (its pictures, Pages and timing are kept). Nothing was published." };
  }
  // 1b) Full authority: on Pages the owner marked as trusted, a post that passed the scan and the Inspector goes live now.
  if (platform === "facebook" && ex.pages?.length) {
    const trusted = (await getSetting(env, "facebook-autopublish", [], true)) || [];
    if (ex.pages.every(id => trusted.includes(id))) {
      const t = new Date().toISOString();
      await set({ status: "approved", inspection: JSON.stringify(inspection), approval_request: "Posted under the owner's full authority for " + ex.page_names.join(", ") + ".", content_hash: await contentHash(item), decided_at: t, decision_note: "Full authority (trusted page)" });
      const row = await env.DB.prepare("SELECT * FROM offic8_content WHERE id=?").bind(id).first();
      const r = await contentAction(env, row, "publish", { origin: currentOrigin });
      const res = r.body.result || {};
      const where = (res.pages || []).map(x => (x.ok ? "✓ " : "✗ ") + x.page + (x.ok ? "" : " — " + x.error)).join(", ");
      telegramSend(env, (r.status === 200 ? "🚀 " + agentName(agent) + " posted on " : "⚠️ " + agentName(agent) + " could not post on ") + ex.page_names.join(", ") + ": " + title + (where ? "\n" + where : "") + (r.status === 200 ? "" : "\n" + (r.body.error || "")) + "\n\n" + body.slice(0, 600)).catch(() => {});
      return r.status === 200
        ? { ok: true, content_id: id, status: "published", inspector: inspection, result: res, message: "Live now: you have full authority on this page." }
        : { ok: false, content_id: id, status: "approved", inspector: inspection, error: "Passed the checks but Facebook refused it: " + (r.body.error || "unknown error") };
    }
  }
  // 2) Secretary prepares the approval request
  let request;
  try {
    const comms = await learningFile(env, "installed/internal-comms.md").then(t => frontmatter(t).body).catch(() => "");
    const s = await agentText(env, "secretary", "You are the OFFIC8 Secretary preparing an approval request for the owner. It must fit one phone screen (about 120 words) with these parts: What, When, Why, Inspector, Risks / to confirm, Recommendation. Never say it is approved, scheduled or posted; only the owner approves and publishes.\n" + comms.slice(0, 2500),
      "ITEM by " + agentName(agent) + ": " + kind + " for " + platform + (ex.page_names ? " (pages: " + ex.page_names.join(", ") + ")" : "") + (ex.series ? " · series " + ex.series : "") + (ex.share_url ? " · shares " + ex.share_url : "") + "\nTITLE: " + title + "\nPLANNED FOR: " + (args.scheduled_for || "not set") + "\nCONTENT (start): " + body.slice(0, 1500) + "\nMEDIA: " + media.length + " file(s)\nINSPECTOR: pass " + inspection.score + "/10 — " + inspection.summary + (inspection.issues.length ? "\nNOTES: " + inspection.issues.map(i => i.problem).join("; ") : ""), 3000);
    request = s.text;
  } catch (error) {
    request = "(Prepared automatically because the Secretary was unavailable: " + String(error.message || error).slice(0, 120) + ")\nWhat: " + kind + " for " + platform + " — " + title + "\nWhen: " + (args.scheduled_for || "not set") + "\nInspector: pass " + inspection.score + "/10 — " + inspection.summary + "\nRecommendation: review the content below before approving.";
  }
  const hash = await contentHash(item);
  await set({ status: "awaiting_approval", inspection: JSON.stringify(inspection), approval_request: request.slice(0, 4000), content_hash: hash });
  await postMessage(env, { kind: "direct", members: ["you", "secretary"], sender: "secretary", recipient: "you", text: "📮 Approval needed — " + title + " (" + platform + ", by " + agentName(agent) + ")\n\n" + request.slice(0, 1500) + "\n\nOpen Settings › Approvals to approve or reject. Nothing is published until you approve and press Publish." }).catch(() => {});
  telegramApprovalMessage(env, id, "📮 Approval needed: " + title + " (" + platform + (ex.page_names ? " → " + ex.page_names.join(", ") : "") + ", by " + agentName(agent) + ")" + (ex.share_url ? "\n🔗 Shares: " + ex.share_url : "") + "\n\n" + telegramPlain(request).slice(0, 1500) + "\n\n" + (kind === "website" ? "(Website page: preview it in OFFIC8 › Settings › Approvals.)" : "Content:\n" + body.slice(0, 1200) + (hashtags.length ? "\n" + hashtags.map(h => h.startsWith("#") ? h : "#" + h).join(" ") : "")) + (media.length ? "\n📎 " + media.length + " media file(s)" : "")).catch(error => console.error("Telegram approval message failed", String(error?.message || error)));
  return { ok: true, content_id: id, status: "awaiting_approval", inspector: inspection, media_urls: media, message: "Passed the Inspector check. The Secretary sent the approval request to the owner. It is NOT published; only the owner can approve and publish it." };
}
function siteSlug(title, id) { return (String(title).toLowerCase().normalize("NFKD").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 40) || "page") + "-" + id.slice(0, 6); }
async function publishContent(env, item, mode, origin) {
  if (item.kind === "website" || item.platform === "website") {
    const slug = siteSlug(item.title, item.id);
    await env.BUCKET.put("sites/" + slug + "/index.html", item.body, { httpMetadata: { contentType: "text/html; charset=utf-8" }, customMetadata: { contentId: item.id, publishedBy: "owner" } });
    return { target: "website", url: "/sites/" + slug + "/" };
  }
  if (item.platform === "facebook" && mode !== "manual" && (env.FACEBOOK_AUTOMATION_PAGE_TOKEN || env.FACEBOOK_PAGE_TOKEN || env.FACEBOOK_USER_TOKEN)) return publishFacebook(env, item, origin);
  if (mode === "manual") return { target: item.platform, manual: true };
  const err = new Error(item.platform === "facebook" ? "Facebook publishing is not connected (add FACEBOOK_PAGE_ID and FACEBOOK_PAGE_TOKEN Worker secrets). Post it yourself, then use Mark as posted." : "No official publishing API is connected for " + item.platform + ". Post it yourself, then use Mark as posted.");
  err.status = 409; throw err;
}
async function contentApi(request, env, url) {
  await ensureTables(env);
  const path = url.pathname, method = request.method;
  if (path === "/api/content" && method === "GET") {
    const status = url.searchParams.get("status");
    const rows = status ? (await env.DB.prepare("SELECT * FROM offic8_content WHERE status=? ORDER BY created_at DESC LIMIT 100").bind(status).all()).results : (await env.DB.prepare("SELECT * FROM offic8_content ORDER BY created_at DESC LIMIT 100").all()).results;
    return json({ items: (rows || []).map(contentRow), publishing: { facebook: Boolean((env.FACEBOOK_AUTOMATION_PAGE_ID && env.FACEBOOK_AUTOMATION_PAGE_TOKEN) || (env.FACEBOOK_PAGE_ID && env.FACEBOOK_PAGE_TOKEN)), website: true } });
  }
  if (path === "/api/content/copy-sources") {
    if (method === "GET") return json({ pages: await copySources(env) });
    const e = await adminRequired(request, env); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    const ids = [...new Set((Array.isArray(b.pages) ? b.pages : []).map(String).filter(x => /^\d{5,20}$/.test(x)))];
    await putSetting(env, "facebook-copy-sources", ids);
    return json({ ok: true, pages: ids });
  }
  if (path === "/api/content/autopublish") {
    if (method === "GET") { const ids = (await getSetting(env, "facebook-autopublish", [], true)) || []; const pages = publicPages(await facebookPages(env).catch(() => [])); return json({ pages: ids.map(id => ({ id, name: pages.find(p => p.id === id)?.name || null, connected: pages.some(p => p.id === id) })) }); }
    const e = await adminRequired(request, env); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    const ids = [...new Set((Array.isArray(b.pages) ? b.pages : []).map(String).filter(x => /^\d{5,20}$/.test(x)))];
    await putSetting(env, "facebook-autopublish", ids);
    return json({ ok: true, pages: ids });
  }
  if (path === "/api/content/fb-pages") {
    const signedIn = await authenticated(request, env);
    if (method === "GET") {
      const managed = await fbManagedPages(env, url.searchParams.get("refresh") === "1");
      const enabled = (await getSetting(env, "facebook-extra-pages", [], true)) || [];
      const mainId = String(env.FACEBOOK_AUTOMATION_PAGE_ID || env.FACEBOOK_PAGE_ID || "");
      if (!signedIn) return json({ managed_count: managed.pages.length, enabled_count: enabled.length, error: managed.error || null, note: "Sign in to see the Page names." });
      return json({ main: mainId, pages: managed.pages.map(p => ({ id: p.id, name: p.name, can_post: p.canPost !== false, main: p.id === mainId, enabled: p.id === mainId || enabled.includes(p.id) })), error: managed.error || null });
    }
    const e = await adminRequired(request, env); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    const ids = [...new Set((Array.isArray(b.pages) ? b.pages : []).map(String).filter(x => /^\d{5,20}$/.test(x)))].slice(0, 25);
    await putSetting(env, "facebook-extra-pages", ids);
    fbPagesCache = null;
    return json({ ok: true, pages: ids });
  }
  if (path === "/api/content/facebook" && method === "GET") {
    const probe = url.searchParams.get("id");
    if (probe && /^\d{5,20}$/.test(probe)) return json(await facebookProbe(env, probe));
    return json(await facebookCheck(env));
  }
  const m = path.match(/^\/api\/content\/([0-9a-f-]{36})(?:\/(approve|reject|publish))?$/);
  if (!m) return json({ error: "Not found." }, 404);
  const row = await env.DB.prepare("SELECT * FROM offic8_content WHERE id=?").bind(m[1]).first();
  if (!row) return json({ error: "Content not found." }, 404);
  if (!m[2] && method === "GET") return json({ item: contentRow(row) });
  if (method !== "POST" || !m[2]) return json({ error: "Method not allowed." }, 405);
  // Only the signed-in owner can approve, reject or publish. Agents have no tool for any of these.
  const authError = await adminRequired(request, env); if (authError) return authError;
  let b = {}; try { b = await request.json(); } catch {}
  const r = await contentAction(env, row, m[2], { note: b.note, mode: b.mode, origin: url.origin });
  return json(r.body, r.status);
}
// One set of rules for every approval channel (Settings › Approvals and Telegram buttons).
async function contentAction(env, row, action, { note = null, mode = "auto", origin = "" } = {}) {
  note = String(note || "").slice(0, 1000) || null;
  const now = new Date().toISOString(), item = contentRow(row);
  const intact = row.content_hash && row.content_hash === await contentHash(row);
  const fail = (status, error) => ({ status, body: { error } });
  if (action === "approve") {
    if (row.status !== "awaiting_approval") return fail(409, "Only items waiting for approval can be approved (this one is " + row.status + ").");
    if (item.inspection?.verdict !== "pass") return fail(409, "This item has not passed the Inspector check.");
    if (!intact) return fail(409, "The content changed after the Inspector check; it must be submitted again.");
    await env.DB.prepare("UPDATE offic8_content SET status='approved', decided_at=?, decision_note=?, updated_at=? WHERE id=? AND status='awaiting_approval'").bind(now, note, now, row.id).run();
    return { status: 200, body: { ok: true, status: "approved" } };
  }
  if (action === "reject") {
    if (!["awaiting_approval", "approved", "changes_requested", "inspection_error"].includes(row.status)) return fail(409, "This item cannot be rejected now (" + row.status + ").");
    await env.DB.prepare("UPDATE offic8_content SET status='rejected', decided_at=?, decision_note=?, updated_at=? WHERE id=?").bind(now, note, now, row.id).run();
    await driveAfterDecision(env, row, false);
    return { status: 200, body: { ok: true, status: "rejected" } };
  }
  if (action !== "publish") return fail(400, "Unknown action.");
  if (row.status !== "approved" || !row.decided_at) return fail(409, "Publishing is allowed only after you approve the item (this one is " + row.status + ").");
  if (item.inspection?.verdict !== "pass" || !intact) return fail(409, "The item no longer matches what the Inspector checked and you approved; it must go through approval again.");
  try {
    const result = await publishContent(env, item, mode === "manual" ? "manual" : "auto", origin);
    await env.DB.prepare("UPDATE offic8_content SET status='published', published_at=?, publish_result=?, updated_at=? WHERE id=? AND status='approved'").bind(now, JSON.stringify(result), now, row.id).run();
    await driveAfterDecision(env, row, true);
    return { status: 200, body: { ok: true, status: "published", result } };
  } catch (error) {
    // Keep the reason on the item so the owner (and we) can see why Facebook refused it.
    await env.DB.prepare("UPDATE offic8_content SET publish_result=?, updated_at=? WHERE id=?").bind(JSON.stringify({ error: String(error.message || error).slice(0, 500), at: now }), now, row.id).run().catch(() => {});
    return fail(error.status || 502, String(error.message || error));
  }
}
// Read-only: what is this Facebook ID (Page or profile) and can any of our tokens reach it? Never returns tokens.
async function facebookProbe(env, id) {
  const pages = await facebookPages(env).catch(() => []);
  const managed = pages.find(p => p.id === id);
  const tries = [...(managed ? [["managed page token", managed.token]] : []), ...(env.FACEBOOK_USER_TOKEN ? [["user token", env.FACEBOOK_USER_TOKEN]] : []), ...pages.filter(p => p.id !== id).map(p => ["token of " + p.name, p.token])];
  const results = [];
  for (const [label, token] of tries) {
    try { const d = await fbGraph(env, id, { params: { fields: "id,name,category,link,followers_count,fan_count,about" }, token }); results.push({ via: label, ok: true, page: d }); break; }
    catch (error) {
      try { const d = await fbGraph(env, id, { params: { fields: "id,name" }, token }); results.push({ via: label, ok: true, basic: d, note: "Only basic fields readable: " + String(error.message).slice(0, 160) }); break; }
      catch (e2) { results.push({ via: label, ok: false, error: String(e2.message || e2).slice(0, 220) }); }
    }
  }
  let permissions = null;
  if (env.FACEBOOK_USER_TOKEN) { try { const d = await fbGraph(env, "me/permissions", { token: env.FACEBOOK_USER_TOKEN }); permissions = (d.data || []).map(x => x.permission + ":" + x.status); } catch (error) { permissions = String(error.message || error).slice(0, 200); } }
  let posts = null;
  if (managed) { try { const d = await fbGraph(env, id + "/posts", { params: { fields: "id,message,created_time", limit: "3" }, token: managed.token }); posts = { ok: true, count: (d.data || []).length, sample: (d.data || []).map(p => ({ id: p.id, when: p.created_time, text: String(p.message || "").slice(0, 120) })) }; } catch (error) { posts = { ok: false, error: String(error.message || error).slice(0, 300) }; } }
  // Which permissions the Page's own token carries (names only), so a missing pages_manage_posts is obvious.
  let page_token = null;
  if (managed) {
    try { const d = await fbGraph(env, "debug_token", { params: { input_token: managed.token }, token: managed.token }); const x = d.data || {}; page_token = { valid: x.is_valid, type: x.type, scopes: x.scopes || [], expires: x.expires_at ? (x.expires_at === 0 ? "never" : new Date(x.expires_at * 1000).toISOString()) : "never", can_publish: (x.scopes || []).includes("pages_manage_posts") }; }
    catch (error) { page_token = { error: String(error.message || error).slice(0, 200) }; }
  }
  return { id, managed: Boolean(managed), can_post: Boolean(managed && managed.canPost !== false), results, posts, user_token_permissions: permissions, page_token };
}
// Read-only check of the Facebook Page connection (never posts).
async function facebookCheck(env) {
  const pageId = env.FACEBOOK_AUTOMATION_PAGE_ID || env.FACEBOOK_PAGE_ID;
  const pageToken = env.FACEBOOK_AUTOMATION_PAGE_TOKEN || env.FACEBOOK_PAGE_TOKEN;
  if (!pageId || !pageToken) return { connected: false, error: "Set the dedicated Facebook automation Page ID and token." };
  const ver = String(env.FACEBOOK_GRAPH_VERSION || "v23.0");
  try {
    const res = await fetch("https://graph.facebook.com/" + ver + "/" + encodeURIComponent(pageId) + "?fields=id,name,link&access_token=" + encodeURIComponent(pageToken), { signal: AbortSignal.timeout(15000) });
    const d = await res.json().catch(() => ({}));
    if (!res.ok || d.error) return { connected: false, version: ver, error: String(d?.error?.message || res.status).slice(0, 200) };
    const pages = publicPages(await facebookPages(env).catch(() => []));
    return { connected: true, version: ver, page: { id: d.id, name: d.name, link: d.link || null }, pages };
  } catch (error) { return { connected: false, version: ver, error: String(error.message || error).slice(0, 200) }; }
}
async function serveSite(env, url) {
  const m = url.pathname.match(/^\/sites\/([a-z0-9-]{1,60})\/?(?:index\.html)?$/);
  if (!m) return new Response("Not found", { status: 404 });
  if (!url.pathname.endsWith("/") && !url.pathname.endsWith(".html")) return Response.redirect(url.origin + "/sites/" + m[1] + "/", 301);
  const obj = await env.BUCKET.get("sites/" + m[1] + "/index.html");
  if (!obj) return new Response("Not found", { status: 404 });
  // Sandbox: the page runs in an opaque origin, so it cannot read OFFIC8 cookies or call OFFIC8 APIs.
  return new Response(obj.body, { headers: { "content-type": "text/html; charset=utf-8", "content-security-policy": "sandbox allow-scripts allow-popups allow-popups-to-escape-sandbox allow-forms; frame-ancestors 'self'", "x-content-type-options": "nosniff", "referrer-policy": "no-referrer", "cache-control": "public, max-age=300" } });
}
async function skillsApi(request, env, url) {
  const c = await loadCatalog(env);
  if (url.pathname === "/api/skills" && request.method === "GET") {
    const skills = await skillDescriptions(env, c.skills);
    return json({ version: c.version, skills: skills.map(s => ({ ...s, agents: Object.keys(c.assignments || {}).filter(a => (c.assignments[a] || []).includes(s.id)) })), assignments: c.assignments, roles: c.roles, brandGuide: c.brandGuide, expertDecision: c.expertDecision || "" });
  }
  return json({ error: "Not found." }, 404);
}
async function curriculumApi(request, env, url) {
  await ensureTables(env);
  const c = await loadCatalog(env);
  if (url.pathname === "/api/learning/curriculum" && request.method === "GET") {
    const agents = [];
    for (const id of Object.keys(c.curriculum || {})) {
      if (!AGENTS.has(id)) continue;
      const st = await curriculumState(env, id);
      const titles = {};
      for (const lv of LEVELS) { try { titles[lv] = (await lessonFor(env, id, lv)).title; } catch { titles[lv] = ""; } }
      agents.push({ id, name: agentName(id), role: c.roles?.[id] || "", ...st, titles, paths: c.curriculum[id] });
    }
    return json({ agents });
  }
  const lm = url.pathname.match(/^\/api\/learning\/lesson\/([a-z0-9_-]+)\/(LOW|MEDIUM|HIGH)$/);
  if (lm && request.method === "GET") {
    try { const L = await lessonFor(env, lm[1], lm[2]); return json({ title: L.title, lesson: L.lesson, keyPoints: L.keyPoints, exercise: L.exercise, criteria: L.criteria, questions: L.quiz.length }); }
    catch (error) { return json({ error: error.message }, 404); }
  }
  const nm = url.pathname.match(/^\/api\/learning\/curriculum\/([a-z0-9_-]+)\/next$/);
  if (nm && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    if (!AGENTS.has(nm[1])) return json({ ok: false, error: "Unknown agent." }, 404);
    try { return json(await runNextCurriculumStep(env, nm[1])); }
    catch (error) { return json({ ok: false, error: String(error.message || error).slice(0, 400) }, 502); }
  }
  const sm = url.pathname.match(/^\/api\/learning\/curriculum\/([a-z0-9_-]+)\/(LOW|MEDIUM|HIGH)\/(lesson|exercise|check)$/);
  if (sm && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    try { return json(await runCurriculumStep(env, sm[1], sm[2], sm[3])); }
    catch (error) { return json({ ok: false, error: String(error.message || error).slice(0, 400) }, 502); }
  }
  return json({ error: "Not found." }, 404);
}

// ---------- Facebook Pages: directory, reading, cross-posting (publishing only after the owner approves) ----------
// Credentials stay in Worker secrets: FACEBOOK_PAGE_ID + FACEBOOK_PAGE_TOKEN (one page), optional
// FACEBOOK_USER_TOKEN (discovers every page the owner manages via /me/accounts), optional FACEBOOK_GRAPH_VERSION.
const fbVer = env => String(env.FACEBOOK_GRAPH_VERSION || "v23.0");
let fbPagesCache = null;
async function fbGraph(env, path, { method = "GET", params = {}, token } = {}) {
  const u = new URL("https://graph.facebook.com/" + fbVer(env) + "/" + path.replace(/^\//, ""));
  const body = new URLSearchParams({ ...Object.fromEntries(Object.entries(params).filter(([, v]) => v !== undefined && v !== null).map(([k, v]) => [k, typeof v === "string" ? v : JSON.stringify(v)])), access_token: token });
  const res = method === "GET" ? await fetch(u + "?" + body, { signal: AbortSignal.timeout(20000) }) : await fetch(u, { method, body, signal: AbortSignal.timeout(60000) });
  const d = await res.json().catch(() => ({}));
  // Facebook sometimes quotes part of a bad token in its error: never pass that on.
  if (!res.ok || d.error) throw new Error("Facebook: " + String(d?.error?.message || res.status).replace(/\b(EAA|AQ)[A-Za-z0-9_-]{6,}/g, "[hidden]").slice(0, 220));
  return d;
}
// Internal list WITH tokens: never return this to an agent or the browser.
async function facebookPages(env) {
  if (fbPagesCache && Date.now() - fbPagesCache.at < 600000) return fbPagesCache.pages;
  const pages = [];
  // Dedicated automation credentials intentionally expose exactly one Page; legacy credentials remain untouched.
  if (env.FACEBOOK_AUTOMATION_PAGE_ID && env.FACEBOOK_AUTOMATION_PAGE_TOKEN) {
    const id = String(env.FACEBOOK_AUTOMATION_PAGE_ID);
    // Works with a Page token, or with a user token that manages the Page: then Facebook hands back the
    // Page's own token (needed to post as the Page).
    let d;
    try { d = await fbGraph(env, id, { params: { fields: "id,name,access_token" }, token: env.FACEBOOK_AUTOMATION_PAGE_TOKEN }); }
    catch { d = await fbGraph(env, id, { params: { fields: "id,name" }, token: env.FACEBOOK_AUTOMATION_PAGE_TOKEN }); }
    pages.push({ id, name: d.name || "Facebook Page", token: d.access_token || env.FACEBOOK_AUTOMATION_PAGE_TOKEN, canPost: true, main: true });
    // Other Pages of the same login are used only after the owner switches them on (Settings › Approvals).
    const extra = (await getSetting(env, "facebook-extra-pages", [], true)) || [];
    if (extra.length) {
      const managed = await fbManagedPages(env).catch(() => ({ pages: [] }));
      for (const p of managed.pages) if (extra.includes(p.id) && p.id !== id) pages.push({ id: p.id, name: p.name, token: p.token, canPost: p.canPost });
    }
    fbPagesCache = { at: Date.now(), pages };
    return pages;
  }
  if (env.FACEBOOK_USER_TOKEN) {
    try {
      const d = await fbGraph(env, "me/accounts", { params: { fields: "id,name,access_token,tasks", limit: "50" }, token: env.FACEBOOK_USER_TOKEN });
      for (const p of d.data || []) if (p.access_token) pages.push({ id: String(p.id), name: p.name, token: p.access_token, canPost: !p.tasks || p.tasks.includes("CREATE_CONTENT") });
    } catch (error) { console.error("Facebook page discovery failed", String(error?.message || error)); }
  }
  if (env.FACEBOOK_PAGE_ID && env.FACEBOOK_PAGE_TOKEN && !pages.some(p => p.id === String(env.FACEBOOK_PAGE_ID))) {
    let name = String(env.FACEBOOK_PAGE_ID);
    try { name = (await fbGraph(env, String(env.FACEBOOK_PAGE_ID), { params: { fields: "name" }, token: env.FACEBOOK_PAGE_TOKEN })).name || name; } catch {}
    pages.unshift({ id: String(env.FACEBOOK_PAGE_ID), name, token: env.FACEBOOK_PAGE_TOKEN, canPost: true, main: true });
  }
  fbPagesCache = { at: Date.now(), pages };
  return pages;
}
const publicPages = pages => pages.map(p => ({ id: p.id, name: p.name, can_post: p.canPost !== false, main: Boolean(p.main) }));
// Every Page the automation login manages (only works when FACEBOOK_AUTOMATION_PAGE_TOKEN is a user token).
let fbManagedCache = null;
async function fbManagedPages(env, fresh = false) {
  if (!fresh && fbManagedCache && Date.now() - fbManagedCache.at < 600000) return fbManagedCache.v;
  const token = env.FACEBOOK_AUTOMATION_PAGE_TOKEN || env.FACEBOOK_USER_TOKEN;
  if (!token) return { pages: [], error: "No Facebook login is connected." };
  let v;
  try {
    const d = await fbGraph(env, "me/accounts", { params: { fields: "id,name,access_token,tasks", limit: "100" }, token });
    v = { pages: (d.data || []).filter(p => p.access_token).map(p => ({ id: String(p.id), name: p.name, token: p.access_token, canPost: !p.tasks || p.tasks.includes("CREATE_CONTENT") })) };
  } catch (error) {
    const msg = String(error.message || error);
    v = { pages: [], error: /accounts|node type \(Page\)/i.test(msg) ? "The saved token is a Page token, so it can only reach that one Page. Save a user token (Graph API Explorer, your OFFIC8 Pages app, tick every Page you want) to use more Pages." : msg.slice(0, 200) };
  }
  fbManagedCache = { at: Date.now(), v };
  return v;
}
function facebookTools(env, agent) {
  if (!(env.FACEBOOK_AUTOMATION_PAGE_TOKEN || env.FACEBOOK_PAGE_TOKEN || env.FACEBOOK_USER_TOKEN)) return [];
  if (!["social", "secretary", "analyst", "inspector", "developer"].includes(agent)) return [];
  return [
    { type: "function", function: { name: "facebook_pages", description: "List the Facebook Pages OFFIC8 manages (names and IDs) so you can choose where a post goes. Use the IDs in submit_for_approval facebook_pages.", parameters: { type: "object", properties: { refresh: { type: "boolean", description: "Optional: true to re-read the list." } }, additionalProperties: false } } },
    { type: "function", function: { name: "copy_facebook_post", description: "Copy (repost) a post's pictures to other Pages of ours with NEW copy. Only works for posts from OUR Pages or from source Pages the owner allowed; for anyone else use share_facebook_post. Get post IDs from facebook_page_overview. When reposting, write fresh copy for each Page in variants (a new first line, that Page's voice and hashtags, same facts) instead of pasting the same text everywhere; each Page becomes its own approval item.", parameters: { type: "object", properties: { post_id: { type: "string", description: "Post ID from facebook_page_overview (looks like 1234567890_9876543210)." }, variants: { type: "array", description: "Copywriting per Page (recommended): one entry per target Page with its own caption.", items: { type: "object", properties: { page_id: { type: "string", description: "Target Page ID or name (from facebook_pages)." }, caption: { type: "string", description: "The new caption for that Page." }, scheduled_for: { type: "string", description: "Optional ISO time for this Page, e.g. 2026-12-06T08:00:00+08:00 (stagger Pages by an hour or more)." } }, required: ["page_id", "caption"] } }, to_pages: { type: "array", items: { type: "string" }, description: "Alternative to variants: the same caption on all these Pages." }, caption: { type: "string", description: "Caption for to_pages. Leave empty to keep the original text." }, scheduled_for: { type: "string", description: "Optional ISO time, e.g. 2026-12-06T08:00:00+08:00." } }, required: ["post_id"], additionalProperties: false } } },
    { type: "function", function: { name: "share_facebook_post", description: "Re-share ANY public Facebook post (another page's too) on our Pages with our own short intro; Facebook shows it as a shared post credited to the original page. Nothing is copied. Write a different intro for each Page in variants.", parameters: { type: "object", properties: { post_url: { type: "string", description: "Public link to the post." }, variants: { type: "array", description: "One intro per Page (recommended).", items: { type: "object", properties: { page_id: { type: "string" }, intro: { type: "string" }, scheduled_for: { type: "string" } }, required: ["page_id", "intro"] } }, intro: { type: "string", description: "Our own words for to_pages: why our followers should see it, plus thanks or credit." }, to_pages: { type: "array", items: { type: "string" }, description: "Target Page IDs (same intro on all)." }, scheduled_for: { type: "string", description: "Optional ISO time." } }, required: ["post_url"], additionalProperties: false } } },
    { type: "function", function: { name: "facebook_page_overview", description: "Read the latest posts of one of OUR Pages, or of a source Page the owner allowed: text, picture count, post IDs, reactions, comments and shares. Use it to study a page before posting and to pick posts to copy. Read-only.", parameters: { type: "object", properties: { page_id: { type: "string", description: "A page ID from facebook_pages or an allowed source page (default: the main page)." }, limit: { type: "integer", description: "How many recent posts (1-15)." } }, additionalProperties: false } } }
  ];
}
// Pages whose posts we may copy: our own, plus sources the owner says we have rights to.
async function copySources(env) { return (await getSetting(env, "facebook-copy-sources", [], true)) || []; }
function readToken(env, pages, pageId) { return pages.find(p => p.id === pageId)?.token || env.FACEBOOK_USER_TOKEN || pages[0]?.token; }
async function copyFacebookPost(env, agent, args, pages) {
  const postId = String(args.post_id || "").trim();
  const m = postId.match(/^(\d{5,20})_(\d{5,30})$/);
  if (!m) return { ok: false, error: "Use a post ID from facebook_page_overview (like 1234567890_9876543210). Links can't be copied; use share_facebook_post for links." };
  const source = m[1], ours = pages.some(p => p.id === source), allowed = (await copySources(env)).includes(source);
  if (!ours && !allowed) return { ok: false, error: "That post isn't from one of our Pages or an owner-approved source, so copying it would break copyright. Use share_facebook_post to share it with credit, or ask the owner to allow this source." };
  let post;
  try { post = await fbGraph(env, postId, { params: { fields: "message,full_picture,attachments{type,media,subattachments{media,type}}" }, token: readToken(env, pages, source) }); }
  catch (error) { return { ok: false, error: String(error.message || error) }; }
  const imgs = [];
  const take = a => { const src = a?.media?.image?.src; if (src && a.type !== "video_inline" && !imgs.includes(src)) imgs.push(src); };
  for (const a of post.attachments?.data || []) { take(a); for (const s of a.subattachments?.data || []) take(s); }
  if (!imgs.length && post.full_picture) imgs.push(post.full_picture);
  const media = [];
  for (const src of imgs.slice(0, 10)) {
    try { const res = await fetch(src, { signal: AbortSignal.timeout(20000) }); if (!res.ok) continue; const type = res.headers.get("content-type") || "image/jpeg"; if (!/^image\//.test(type)) continue; const f = await saveAgentFile(env, agent, new Uint8Array(await res.arrayBuffer()), "repost-" + media.length + "." + (type.split("/")[1] || "jpg").replace("jpeg", "jpg"), type); media.push(f.url); } catch {}
  }
  const caption = String(args.caption || "").trim() || String(post.message || "").trim();
  if (!caption && !media.length) return { ok: false, error: "That post has no text or pictures to copy." };
  const alt = media.length ? media.length + " picture(s) copied from " + (ours ? "our page" : "an owner-approved source") : "";
  const variants = fbVariants(args.variants, pages, "caption");
  if (variants.error) return { ok: false, error: variants.error };
  if (variants.list.length) {
    // Copywriting per Page: each Page gets its own caption and its own approval item.
    const items = [];
    for (const v of variants.list) {
      const r = await submitContent(env, agent, { kind: "post", platform: "facebook", title: "Repost " + postId + " → " + v.page.name, body: v.text || caption || "📸", media_urls: media, facebook_pages: [v.page.id], scheduled_for: v.scheduled_for || args.scheduled_for, alt_text: alt });
      items.push({ page: v.page.name, ok: r.ok !== false, status: r.status, content_id: r.content_id, message: r.message || r.error });
    }
    return { ok: items.some(x => x.ok), items, original_text: String(post.message || "").slice(0, 600), note: "One approval item per Page. Nothing is posted until the owner approves (or the Page has full authority)." };
  }
  return submitContent(env, agent, { kind: "post", platform: "facebook", title: "Repost " + postId, body: caption || "📸", media_urls: media, facebook_pages: args.to_pages, scheduled_for: args.scheduled_for, alt_text: alt });
}
// [{ page_id, caption|intro, scheduled_for }] -> pages we manage, at most 10, one per Page.
function fbVariants(raw, pages, field) {
  const list = [];
  for (const v of (Array.isArray(raw) ? raw : []).slice(0, 10)) {
    const key = String(v?.page_id || v?.page || "").trim();
    const page = pages.find(p => p.id === key || p.name.toLowerCase() === key.toLowerCase());
    if (!page) return { list: [], error: "Unknown Page " + JSON.stringify(key) + ". Use facebook_pages for the IDs; the owner switches Pages on in Settings › Approvals." };
    if (page.canPost === false) return { list: [], error: "OFFIC8 may not post on " + page.name + "." };
    if (list.some(x => x.page.id === page.id)) continue;
    list.push({ page, text: String(v?.[field] || "").trim().slice(0, 20000), scheduled_for: v?.scheduled_for ? String(v.scheduled_for) : "" });
  }
  return { list };
}
async function facebookToolCall(env, name, args, agent) {
  const pages = await (args?.refresh ? (fbPagesCache = null, facebookPages(env)) : facebookPages(env));
  if (name === "copy_facebook_post") return copyFacebookPost(env, agent, args, pages);
  if (name === "share_facebook_post") {
    const u = String(args.post_url || "").trim();
    if (!/^https:\/\/(www\.|m\.|web\.)?(facebook\.com|fb\.watch)\//i.test(u)) return { ok: false, error: "post_url must be a public facebook.com or fb.watch link." };
    const variants = fbVariants(args.variants, pages, "intro");
    if (variants.error) return { ok: false, error: variants.error };
    if (variants.list.length) {
      const items = [];
      for (const v of variants.list) {
        const r = await submitContent(env, agent, { kind: "post", platform: "facebook", title: "Share → " + v.page.name + ": " + u.slice(0, 60), body: v.text || String(args.intro || "").trim(), share_url: u, facebook_pages: [v.page.id], scheduled_for: v.scheduled_for || args.scheduled_for });
        items.push({ page: v.page.name, ok: r.ok !== false, status: r.status, content_id: r.content_id, message: r.message || r.error });
      }
      return { ok: items.some(x => x.ok), items };
    }
    return submitContent(env, agent, { kind: "post", platform: "facebook", title: "Share: " + u.slice(0, 80), body: String(args.intro || "").trim(), share_url: u, facebook_pages: args.to_pages, scheduled_for: args.scheduled_for });
  }
  if (name === "facebook_pages") { const trusted = (await getSetting(env, "facebook-autopublish", [], true)) || []; return pages.length ? { ok: true, pages: publicPages(pages).map(p => ({ ...p, full_authority: trusted.includes(p.id) })), note: "full_authority pages: your post goes live as soon as the Inspector passes it; others wait for the owner's OK." } : { ok: false, error: "No Facebook Page is connected yet." }; }
  const wanted = String(args?.page_id || "");
  const sources = await copySources(env);
  const page = pages.find(p => p.id === wanted) || (sources.includes(wanted) ? { id: wanted, name: "source page " + wanted, token: readToken(env, pages, wanted) } : null) || pages[0];
  if (!page) return { ok: false, error: "No Facebook Page is connected yet." };
  try {
    const limit = String(Math.max(1, Math.min(15, Number(args?.limit) || 8)));
    let d, note = "";
    try { d = await fbGraph(env, page.id + "/posts", { params: { fields: "id,message,created_time,permalink_url,shares,full_picture,attachments{type,subattachments{type}},reactions.summary(true).limit(0),comments.summary(true).limit(0)", limit }, token: page.token }); }
    catch (first) { d = await fbGraph(env, page.id + "/posts", { params: { fields: "id,message,created_time,permalink_url,full_picture", limit }, token: page.token }); note = "Reactions and comments are not readable with the current token; text and pictures only."; }
    return { ok: true, page: { id: page.id, name: page.name }, posts: (d.data || []).map(p => ({ post_id: p.id, when: p.created_time, text: String(p.message || "").slice(0, 400), pictures: (p.attachments?.data || []).reduce((n, a) => n + (a.subattachments?.data?.length || (a.type && /photo|album/.test(a.type) ? 1 : 0)), 0) || (p.full_picture ? 1 : 0), link: p.permalink_url, reactions: p.reactions?.summary?.total_count ?? null, comments: p.comments?.summary?.total_count ?? null, shares: p.shares?.count ?? 0 })), ...(note ? { note } : {}) };
  } catch (error) { return { ok: false, page: { id: page.id, name: page.name }, error: String(error.message || error) + " (the Page token may need the pages_read_engagement permission)" }; }
}
// Credentials and private details must never reach a public post: checked before the Inspector even sees it.
function secretScan(text) {
  const s = String(text || "");
  const rules = [
    [/\bsk-[A-Za-z0-9_-]{12,}/, "an API key (sk-…)"], [/\bEAA[A-Za-z0-9]{20,}/, "a Facebook access token"], [/\bAKIA[0-9A-Z]{16}\b/, "an AWS key"],
    [/\bgh[pousr]_[A-Za-z0-9]{20,}/, "a GitHub token"], [/\bxox[abposr]-[A-Za-z0-9-]{10,}/, "a Slack token"], [/\bAIza[0-9A-Za-z_-]{30,}/, "a Google API key"],
    [/\b\d{8,10}:[A-Za-z0-9_-]{30,}\b/, "a Telegram bot token"], [/bearer\s+[A-Za-z0-9._-]{20,}/i, "a bearer token"],
    [/-----BEGIN [A-Z ]*PRIVATE KEY-----/, "a private key"], [/\b(password|passwd|secret|api[_ -]?key|token)\s*[:=]\s*\S{6,}/i, "a password or key value"],
    [/\b[0-9a-f]{32}\b/i, "a long account or database ID"], [/\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/i, "an internal ID"],
    [/https?:\/\/[^\s]*(\.run\.app|gateway\.ai\.cloudflare\.com|dash\.cloudflare\.com|\/api\/admin|\/api\/registry)[^\s]*/i, "an internal service or admin link"],
    [/[a-z0-9-]+\.[a-z0-9-]+\.workers\.dev|\/api\/(chat|content|work-files|telegram)\b/i, "the OFFIC8 app address (it must stay private)"]
  ];
  return rules.filter(([re]) => re.test(s)).map(([, what]) => what);
}
function parseSchedule(v) {
  const t = Date.parse(String(v || ""));
  if (!Number.isFinite(t) || !/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(String(v))) return null;
  const sec = Math.floor(t / 1000), now = Date.now() / 1000;
  return sec >= now + 11 * 60 && sec <= now + 29 * 86400 ? sec : null; // Facebook accepts 10 minutes to 30 days ahead
}
async function fbPublishTo(env, page, item, origin) {
  const tags = (item.hashtags || []).map(h => h.startsWith("#") ? h : "#" + h).join(" ");
  const message = item.body + (tags && !item.body.includes(tags) ? "\n\n" + tags : "");
  const extra = item.extra || {};
  const when = parseSchedule(item.scheduled_for);
  const timing = when ? { published: "false", scheduled_publish_time: String(when) } : {};
  const kinds = [];
  for (const u of item.media || []) {
    const m = u.match(/^\/api\/work-files\/([^/]+)\/([^/?#]+)/);
    const head = m ? await env.BUCKET.head("work-files/" + m[1] + "/" + m[2]).catch(() => null) : null;
    kinds.push({ url: origin + u, type: head?.httpMetadata?.contentType || "" });
  }
  const images = kinds.filter(k => /^image\//.test(k.type) || !k.type), videos = kinds.filter(k => /^video\//.test(k.type));
  if (videos.length) {
    const d = await fbGraph(env, page.id + "/videos", { method: "POST", params: { file_url: videos[0].url, description: message, ...timing }, token: page.token });
    return { id: d.id, type: "video" };
  }
  if (extra.share_url && !images.length) {
    const d = await fbGraph(env, page.id + "/feed", { method: "POST", params: { message, link: extra.share_url, ...timing }, token: page.token });
    return { id: d.id, type: "share" };
  }
  if (images.length === 1 && !extra.share_url) {
    const d = await fbGraph(env, page.id + "/photos", { method: "POST", params: { url: images[0].url, caption: message, ...timing }, token: page.token });
    return { id: d.post_id || d.id, type: "photo" };
  }
  if (images.length) {
    const ids = [];
    for (const img of images.slice(0, 10)) ids.push((await fbGraph(env, page.id + "/photos", { method: "POST", params: { url: img.url, published: "false", ...(when ? { temporary: "true" } : {}) }, token: page.token })).id);
    const d = await fbGraph(env, page.id + "/feed", { method: "POST", params: { message: message + (extra.share_url ? "\n\n" + extra.share_url : ""), attached_media: ids.map(id => ({ media_fbid: id })), ...timing }, token: page.token });
    return { id: d.id, type: "photos", count: ids.length };
  }
  const d = await fbGraph(env, page.id + "/feed", { method: "POST", params: { message, ...timing }, token: page.token });
  return { id: d.id, type: "text" };
}
async function publishFacebook(env, item, origin) {
  const pages = await facebookPages(env);
  if (!pages.length) { const e = new Error("Facebook publishing is not connected. Post it yourself, then use Mark as posted."); e.status = 409; throw e; }
  const wanted = (item.extra?.pages || []).map(String);
  const targets = wanted.length ? pages.filter(p => wanted.includes(p.id)) : [pages[0]];
  if (!targets.length) { const e = new Error("None of the chosen Facebook Pages are connected any more."); e.status = 409; throw e; }
  const results = [];
  for (const page of targets) {
    try { results.push({ page: page.name, page_id: page.id, ok: true, ...(await fbPublishTo(env, page, item, origin)) }); }
    catch (error) { results.push({ page: page.name, page_id: page.id, ok: false, error: String(error.message || error) }); }
  }
  if (!results.some(r => r.ok)) { const e = new Error(results.map(r => r.page + ": " + r.error).join(" · ")); e.status = 502; throw e; }
  return { target: "facebook", scheduled: parseSchedule(item.scheduled_for) ? item.scheduled_for : null, pages: results };
}

// ---------- Office audio ----------
// Office clips use the same voice engine as chat replies, voice notes and calls (Cloud TTS when its key is set),
// so an agent sounds the same everywhere.
function officeVoiceEngine(env) { return env.GOOGLE_TTS_API_KEY ? "cloud:" + String(env.TTS_LANGUAGE || "en-US") : "gemini"; }
async function makeOfficeAudio(env, agent, events = AUDIO_EVENTS) {
  const cloud = Boolean(env.GOOGLE_TTS_API_KEY);
  let route = null, rt = null;
  if (!cloud) {
    route = await aiRoute(env);
    if (route.mode !== "gateway") throw new Error("Office audio uses the Cloudflare AI Gateway route.");
    rt = await speechModelsFor(env, agent);
    if (!rt.speech.length) throw new Error("No speech model found. Add a Gemini TTS model in API Management.");
  }
  const bio = await agentBio(env, agent), voice = await agentVoice(env, agent), done = [], failed = [];
  for (const ev of events) {
    try {
      const line = String(bio.lines[ev] || "").trim();
      if (!line) throw new Error("No line written for this event.");
      const a = cloud ? await cloudTts(env, agent, line, "MP3") : (await speakText(env, route, agent, rt, line, AUDIO_TONE[ev])).value;
      await env.BUCKET.put("office-audio/" + agent + "/" + ev, a.bytes, { httpMetadata: { contentType: a.type }, customMetadata: { line, voice, engine: officeVoiceEngine(env), generatedAt: new Date().toISOString() } });
      done.push(ev);
    } catch (error) { failed.push({ event: ev, error: String(error.message || error).slice(0, 200) }); }
  }
  return { done, failed, engine: officeVoiceEngine(env), voice };
}
// Re-makes every agent's office clips once when the voice engine or an agent's voice changes (runs from the minute cron).
// Lines agents say on the office map during their routine (same list as RT_LINES in index.html).
const ROUTINE_LINES = {"check": ["How's it going here?", "Status check — on track?", "Need anything from me?", "Nice progress. Keep it up."], "reply": ["On track, Secretary.", "Almost done with this part.", "All good here.", "I'll have it ready soon."], "bm": ["Quick update: all systems healthy.", "Services are running smoothly today.", "I've checked the agents — everyone's available."], "bmReply": ["Thanks, noted.", "Good — let's keep it that way.", "Perfect. I'll tell the Chief."], "open": ["Okay team — quick hourly check-in."], "close": ["Thanks, everyone. Back to work!"], "call": ["Calling everyone to the meeting room now."], "meet": ["My tasks are on schedule.", "No blockers on my side.", "I'll share the draft right after this.", "I need a quick review from the Inspector.", "Research for that request is almost done."], "cafe": ["Coffee break — two minutes.", "This latte is perfect.", "Back to my desk after this."], "barista": ["Fresh coffee in the pantry!", "Anyone need a refill?", "New pastries are out."], "brb": ["Be right back."]};
const ROUTINE_SPEAKERS = {"secretary": ["check", "bmReply", "open", "close", "call", "brb"], "health": ["bm", "meet", "brb"], "barista": ["barista", "meet", "brb"], "analyst": ["reply", "meet", "cafe", "brb"], "inspector": ["reply", "meet", "cafe", "brb"], "developer": ["reply", "meet", "cafe", "brb"], "architect": ["reply", "meet", "cafe", "brb"], "social": ["reply", "meet", "cafe", "brb"], "transcriptionist": ["reply", "meet", "cafe", "brb"]};
async function ensureOfficeVoices(env) {
  const want = officeVoiceEngine(env);
  const state = await getSetting(env, "office-audio-voices", {}, true) || {};
  if (state.busyUntil && Date.now() < state.busyUntil) return;
  const todo = [];
  for (const agent of AGENTS) { const v = await agentVoice(env, agent); if (state.agents?.[agent] !== want + "|" + v) todo.push([agent, v]); }
  if (!todo.length) return;
  await putSetting(env, "office-audio-voices", { ...state, busyUntil: Date.now() + 5 * 60000 });
  const agents = { ...(state.agents || {}) };
  for (const [agent, v] of todo) {
    const r = await makeOfficeAudio(env, agent).catch(error => ({ done: [], failed: [{ error: String(error.message || error) }] }));
    if (r.done.length || r.failed.every(f => /No line written/.test(f.error || ""))) agents[agent] = want + "|" + v;
  }
  await putSetting(env, "office-audio-voices", { agents, at: new Date().toISOString() });
}
async function agentDefaultsApi(request, env) {
  const out = {};
  for (const id of AGENTS) out[id] = { bioText: defaultBioText(id), lines: DEFAULT_BIOS[id]?.lines || {}, learningFocus: DEFAULT_BIOS[id]?.learningFocus || [] };
  return json({ agents: out, events: AUDIO_EVENTS, eventLabels: AUDIO_EVENT_LABEL });
}
async function speechModelsFor(env, agent) {
  const rt = await agentRuntime(env, agent);
  if (rt.speech.length) return rt;
  const any = (await env.DB.prepare("SELECT alias FROM offic8_models WHERE kind='speech' ORDER BY created_at LIMIT 2").all()).results || [];
  return { ...rt, speech: any.map(r => r.alias) };
}
async function audioApi(request, env, agent, event) {
  if (!AGENTS.has(agent)) return json({ error: "Unknown agent." }, 404);
  // Routine lines on the office map ("line?k=check.2"): only these fixed lines, and only once their voice has been made.
  if (event === "line" && request.method === "GET") {
    const m = String(new URL(request.url).searchParams.get("k") || "").match(/^([a-zA-Z]+)\.(\d{1,2})$/);
    const text = m && ROUTINE_LINES[m[1]]?.[Number(m[2])];
    if (!text) return json({ error: "Unknown line." }, 404);
    return cachedVoice(env, agent, text); // made bit by bit by the minute cron (officeVoiceTick), within the daily limit
  }
  if (event === "generate" && request.method === "POST") {
    const e = await adminRequired(request, env); if (e) return e;
    let b = {}; try { b = await request.json(); } catch {}
    try { const r = await makeOfficeAudio(env, agent, AUDIO_EVENTS.includes(b.event) ? [b.event] : AUDIO_EVENTS); return json({ ok: !r.failed.length, agent, ...r }); }
    catch (error) { return json({ error: String(error.message || error) }, 400); }
  }
  if (event === "status" && request.method === "GET") {
    const listed = await env.BUCKET.list({ prefix: "office-audio/" + agent + "/", include: ["customMetadata"] });
    return json({ agent, have: listed.objects.map(o => o.key.split("/").pop()), clips: listed.objects.map(o => ({ event: o.key.split("/").pop(), voice: o.customMetadata?.voice || null, engine: o.customMetadata?.engine || null, made: o.customMetadata?.generatedAt || o.uploaded })) });
  }
  if (AUDIO_EVENTS.includes(event) && request.method === "GET") {
    const obj = await env.BUCKET.get("office-audio/" + agent + "/" + event);
    if (!obj) return json({ error: "Not generated yet." }, 404);
    return new Response(obj.body, { headers: { "content-type": obj.httpMetadata?.contentType || "audio/wav", "cache-control": "no-cache", etag: obj.httpEtag } });
  }
  return json({ error: "Not found." }, 404);
}

// ---------- Voice: text-to-speech for replies, speech-to-text for voice messages ----------
async function speakText(env, route, agent, rt, text, tone = "Say naturally", voiceOverride = "") {
  return withFallback(rt.speech, async alias => {
    const m = await gwModel(env, alias);
    const voice = voiceOverride || await agentVoice(env, agent);
    if (m.provider === "openai") { const res = await gwFetch(env, route, "openai/audio/speech", { body: { model: m.model, input: text, voice: voice.toLowerCase() }, agent, raw: true, timeout: 60000 }); return { bytes: new Uint8Array(await res.arrayBuffer()), type: (res.headers.get("content-type") || "audio/mpeg").split(";")[0] }; }
    let d, inl;
    for (let attempt = 0; attempt < 2 && !inl?.data; attempt++) {
    d = await gwFetch(env, route, "google-ai-studio/v1beta/models/" + encodeURIComponent(m.model) + ":generateContent", { body: { contents: [{ parts: [{ text: (attempt ? "Read this aloud exactly as written. " : "") + tone + ": " + text }] }], generationConfig: { responseModalities: ["AUDIO"], speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } } } }, agent, timeout: 90000 });
    const part = (d?.candidates?.[0]?.content?.parts || []).find(x => x.inlineData || x.inline_data); inl = part?.inlineData || part?.inline_data;
    }
    if (!inl?.data) throw new Error("The speech model returned no audio.");
    const mime = String(inl.mimeType || inl.mime_type || ""), rate = +(mime.match(/rate=(\d+)/)?.[1] || 24000), bytes = b64ToBytes(inl.data);
    return /L16|pcm/i.test(mime) || !mime ? { bytes: pcmToWav(bytes, rate), type: "audio/wav" } : { bytes, type: mime.split(";")[0] };
  });
}
// Turn a chat reply into something pleasant to listen to (no markdown, links or code; about 45 seconds max).
function speakable(text, max = 700) {
  let t = String(text || "").replace(/```[\s\S]*?```/g, " (code is in the message) ").replace(/https?:\/\/\S+/g, " (link in the message) ").replace(/[*_#>`|~]+/g, " ").replace(/^\s*[-•]\s+/gm, "").replace(/\s+/g, " ").trim();
  if (t.length > max) { const cut = t.slice(0, max); const end = Math.max(cut.lastIndexOf(". "), cut.lastIndexOf("! "), cut.lastIndexOf("? ")); t = (end > max * 0.5 ? cut.slice(0, end + 1) : cut) + " The full details are in the message."; }
  return t;
}
const CHIRP3_VOICES = new Set(["Achernar","Achird","Algenib","Algieba","Alnilam","Aoede","Autonoe","Callirrhoe","Charon","Despina","Enceladus","Erinome","Fenrir","Gacrux","Iapetus","Kore","Laomedeia","Leda","Orus","Pulcherrima","Puck","Rasalgethi","Sadachbia","Sadaltager","Schedar","Sulafat","Umbriel","Vindemiatrix","Zephyr","Zubenelgenubi"]);
// Google Cloud Text-to-Speech (Chirp 3 HD): same voice names as Gemini, and it can output OGG/Opus (Telegram voice notes) or MP3.
async function cloudTts(env, agent, text, encoding = "OGG_OPUS", voiceOverride = "") {
  const key = String(env.GOOGLE_TTS_API_KEY || "").trim();
  if (!key) throw new Error("GOOGLE_TTS_API_KEY is not set.");
  let voice = voiceOverride || await agentVoice(env, agent);
  voice = [...CHIRP3_VOICES].find(v => v.toLowerCase() === String(voice).toLowerCase()) || "Kore";
  const lang = String(env.TTS_LANGUAGE || "en-US");
  const res = await fetch("https://texttospeech.googleapis.com/v1/text:synthesize", { method: "POST", headers: { "content-type": "application/json", "x-goog-api-key": key }, body: JSON.stringify({ input: { text }, voice: { languageCode: lang, name: lang + "-Chirp3-HD-" + voice }, audioConfig: { audioEncoding: encoding } }), signal: AbortSignal.timeout(45000) });
  const d = await res.json().catch(() => ({}));
  if (!res.ok || !d.audioContent) throw new Error("Google Cloud TTS: " + String(d?.error?.message || res.status).slice(0, 200));
  return { bytes: b64ToBytes(d.audioContent), type: encoding === "MP3" ? "audio/mpeg" : "audio/ogg", engine: "cloud" };
}
// Spoken replies are cached in R2: same agent + voice + engine + format + words = same file, no new TTS call.
async function ttsCacheKey(env, agent, text, opts = {}) {
  const words = speakable(text, opts.max || 700);
  if (!words) throw new Error("Nothing to say.");
  const voice = opts.voice || await agentVoice(env, agent);
  const engine = env.GOOGLE_TTS_API_KEY ? "cloud:" + String(env.TTS_LANGUAGE || "en-US") : "gemini";
  return "tts-cache/" + agent + "/" + b64(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(JSON.stringify([voice, engine, opts.format || "any", words]))));
}
// A voice that was already made (never makes a new one): office lines and scenes use this so the map never spends the voice limit.
async function cachedVoice(env, agent, text) {
  try { const hit = await env.BUCKET.get(await ttsCacheKey(env, agent, text, { max: 200 })); if (hit) return new Response(hit.body, { headers: { "content-type": hit.httpMetadata?.contentType || "audio/wav", "cache-control": "private, max-age=86400" } }); } catch {}
  return json({ error: "No voice yet." }, 404);
}
async function speakReply(env, agent, text, opts = {}) {
  // While the preloaded office library is pending, reserve Gemini/TTS capacity for that queue only.
  if (!opts.officeQueue) {
    try {
      await scenesTable(env);
      const pendingLibrary = await env.DB.prepare("SELECT 1 AS pending FROM offic8_scenes WHERE day='library' AND pending>0 LIMIT 1").first();
      if (pendingLibrary) throw new Error("TTS is temporarily reserved for the preloaded OFFIC8 voice library.");
    } catch (error) {
      if (String(error?.message || error).includes("reserved for the preloaded OFFIC8 voice library")) throw error;
      console.error("Could not verify office TTS queue reservation", String(error?.message || error));
      throw new Error("TTS is paused because the preloaded office voice queue status could not be verified.");
    }
  }
  const voice = opts.voice || await agentVoice(env, agent);
  const engine = env.GOOGLE_TTS_API_KEY ? "cloud:" + String(env.TTS_LANGUAGE || "en-US") : "gemini";
  const key = await ttsCacheKey(env, agent, text, { ...opts, voice });
  try { const hit = await env.BUCKET.get(key); if (hit) return { bytes: new Uint8Array(await hit.arrayBuffer()), type: hit.httpMetadata?.contentType || "audio/wav", cached: true }; } catch {}
  const a = await speakReplyUncached(env, agent, text, opts);
  try { await env.BUCKET.put(key, a.bytes, { httpMetadata: { contentType: a.type }, customMetadata: { agent, voice, engine } }); } catch (error) { console.error("TTS cache write failed", String(error?.message || error)); }
  return a;
}
// Google Cloud TTS first when its key is set; if it fails (quota, API off, network) the Gemini voice is used instead.
// allowGemini:false skips that fallback (the office voice queue uses it to keep Gemini's small daily limit for calls).
async function speakReplyUncached(env, agent, text, { format = "any", max = 700, voice = "", allowGemini = true } = {}) {
  if (env.GOOGLE_TTS_API_KEY) {
    const words = speakable(text, max);
    if (!words) throw new Error("Nothing to say.");
    try { return { ...await cloudTts(env, agent, words, format === "voice-note" ? "OGG_OPUS" : "MP3", voice), engine: "cloud" }; }
    catch (error) {
      console.error("Cloud TTS failed" + (allowGemini ? ", using Gemini voice" : ""), String(error.message || error));
      if (!allowGemini) throw new Error("Cloud TTS failed: " + String(error.message || error).slice(0, 160));
    }
  }
  const route = await aiRoute(env);
  if (route.mode !== "gateway") throw new Error("Voice replies use the Cloudflare AI Gateway route.");
  const rt = await speechModelsFor(env, agent);
  if (!rt.speech.length) throw new Error("No speech model found. Add a Gemini TTS model in API Management.");
  const words = speakable(text, max);
  if (!words) throw new Error("Nothing to say.");
  return { ...(await speakText(env, route, agent, rt, words, "Say naturally", voice)).value, engine: "gemini" };
}
const STT_GROQ_MODEL = "whisper-large-v3-turbo";
const STT_GEMINI_MODEL = "gemini-2.5-flash";
async function transcribeAudio(env, bytes, mime = "audio/ogg", agent = "secretary") {
  const route = await aiRoute(env);
  if (route.mode !== "gateway") throw new Error("Speech-to-text uses the Cloudflare AI Gateway route.");
  if (!bytes?.byteLength) throw new Error("The recording is empty.");
  if (bytes.byteLength > 20 * 1024 * 1024) throw new Error("The recording is too long (max about 20 MB).");
  const type = String(mime || "audio/ogg").split(";")[0];
  const ext = { "audio/ogg": "ogg", "audio/opus": "ogg", "audio/webm": "webm", "video/webm": "webm", "audio/mp4": "m4a", "audio/x-m4a": "m4a", "audio/mpeg": "mp3", "audio/wav": "wav", "audio/x-wav": "wav", "video/mp4": "mp4" }[type] || "ogg";
  const errors = [];
  // 1) Groq Whisper (free tier, fast, good with English/Filipino/Taglish)
  try {
    const form = new FormData();
    form.append("file", new Blob([bytes], { type }), "voice." + ext);
    form.append("model", STT_GROQ_MODEL);
    form.append("response_format", "json");
    form.append("temperature", "0");
    const d = await gwFetch(env, route, "groq/audio/transcriptions", { body: form, agent, timeout: 60000, retries: 2 });
    const text = String(d?.text || "").trim();
    if (text) return { text, engine: "Groq Whisper" };
    errors.push("Whisper heard nothing");
  } catch (error) { errors.push("Whisper: " + String(error.message || error).slice(0, 160)); }
  // 2) Gemini fallback
  try {
    let bin = ""; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    const d = await gwFetch(env, route, "google-ai-studio/v1beta/models/" + STT_GEMINI_MODEL + ":generateContent", { body: { contents: [{ parts: [{ text: "Transcribe this voice message exactly as spoken (it may be English, Filipino or Taglish). Reply with the transcript only." }, { inlineData: { mimeType: type === "audio/opus" ? "audio/ogg" : type, data: btoa(bin) } }] }], generationConfig: { temperature: 0 } }, agent, timeout: 60000, retries: 2 });
    const text = (d?.candidates?.[0]?.content?.parts || []).map(p => p.text || "").join("").trim();
    if (text) return { text, engine: "Gemini" };
    errors.push("Gemini heard nothing");
  } catch (error) { errors.push("Gemini: " + String(error.message || error).slice(0, 160)); }
  throw new Error("Could not understand the recording. " + errors.join(" · "));
}
async function voiceApi(request, env, url) {
  if (url.pathname === "/api/transcribe" && request.method === "POST") {
    const bytes = new Uint8Array(await request.arrayBuffer());
    try { return json(await transcribeAudio(env, bytes, request.headers.get("content-type") || "audio/webm")); }
    catch (error) { return json({ error: String(error.message || error) }, 502); }
  }
  const m = url.pathname.match(/^\/api\/speak\/([^/]+)$/);
  if (m && request.method === "POST") {
    const agent = decodeURIComponent(m[1]);
    if (!AGENTS.has(agent)) return json({ error: "Unknown agent." }, 404);
    let b = {}; try { b = await request.json(); } catch {}
    try { const a = await speakReply(env, agent, String(b.text || "").slice(0, 6000), THEME_VOICE_RE.test(String(b.voice || "")) ? { voice: String(b.voice) } : {}); return new Response(a.bytes, { headers: { "content-type": a.type, "cache-control": "no-store" } }); }
    catch (error) { return json({ error: String(error.message || error) }, 502); }
  }
  return json({ error: "Not found." }, 404);
}
async function audioStatusAll(env) {
  const listed = await env.BUCKET.list({ prefix: "office-audio/", limit: 500 });
  const have = {};
  for (const o of listed.objects) { const [, a, ev] = o.key.split("/"); (have[a] ||= []).push(ev); }
  return json({ have, events: AUDIO_EVENTS });
}

// ---------- Telegram (notifications + morning report) ----------
async function telegramApi(method, env, body) {
  if (!env.TELEGRAM_BOT_TOKEN) throw new Error("Add the TELEGRAM_BOT_TOKEN secret to the offic8 Worker first.");
  const res = await fetch("https://api.telegram.org/bot" + env.TELEGRAM_BOT_TOKEN + "/" + method, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body || {}), signal: AbortSignal.timeout(15000) });
  const data = await res.json().catch(() => ({}));
  if (!data.ok) throw new Error("Telegram: " + String(data.description || res.status).slice(0, 200));
  return data.result;
}
// ---- Telegram approval buttons (same rules as Settings › Approvals, via contentAction) ----
function canAutoPublish(env, item) { return item.kind === "website" || item.platform === "website" || (item.platform === "facebook" && Boolean(env.FACEBOOK_AUTOMATION_PAGE_TOKEN || env.FACEBOOK_PAGE_TOKEN || env.FACEBOOK_USER_TOKEN)); }
function approvalKeyboard(env, item, stage) {
  const b = (text, act) => ({ text, callback_data: "apv:" + act + ":" + item.id });
  if (stage === "awaiting_approval") return [[b("✅ Approve", "approve"), b("✗ Reject", "reject")]];
  if (stage === "approved") return [[...(canAutoPublish(env, item) ? [b("🚀 Publish", "publish")] : [b("✔ Mark as posted", "manual")]), b("✗ Withdraw", "reject")]];
  if (stage === "confirm") return [[b("Yes, publish now", "publishyes"), b("Cancel", "cancel")]];
  return [];
}
async function ensureTelegramCallbacks(env) {
  const tg = await getSetting(env, "telegram", {}, true) || {};
  if (tg.callbacks === 1 || !env.TELEGRAM_BOT_TOKEN) return;
  const info = await telegramApi("getWebhookInfo", env, {});
  if (info?.url) await telegramApi("setWebhook", env, { url: info.url, secret_token: await telegramSecret(env), allowed_updates: ["message", "callback_query"] });
  await putSetting(env, "telegram", { ...tg, callbacks: 1 });
}
async function telegramApprovalMessage(env, id, text) {
  const tg = await getSetting(env, "telegram", {}, true) || {};
  if (!env.TELEGRAM_BOT_TOKEN || !tg.chatId) return false;
  await ensureTelegramCallbacks(env).catch(error => console.error("Telegram callbacks setup failed", String(error?.message || error)));
  await telegramApi("sendMessage", env, { chat_id: tg.chatId, text: String(text).slice(0, 3900), disable_web_page_preview: true, reply_markup: { inline_keyboard: approvalKeyboard(env, { id }, "awaiting_approval") } });
  return true;
}
async function telegramApprovalButton(env, cq, origin) {
  const tg = await getSetting(env, "telegram", {}, true) || {};
  const chatId = cq.message?.chat?.id, messageId = cq.message?.message_id;
  const answer = (text, alert = false) => telegramApi("answerCallbackQuery", env, { callback_query_id: cq.id, text: String(text).slice(0, 190), show_alert: alert }).catch(() => {});
  // Only the linked owner's chat can approve, reject or publish.
  if (!chatId || String(chatId) !== String(tg.chatId) || String(cq.from?.id) !== String(tg.chatId)) return answer("Not allowed.", true);
  const pc = String(cq.data || "").match(/^pcall:(approve|reject):([0-9a-f-]{36})$/);
  if (pc) {
    const r = await decideContactCall(env, pc[2], pc[1] === "approve");
    const base = String(cq.message?.text || "").split("\n\n— ")[0];
    await telegramApi("editMessageText", env, { chat_id: chatId, message_id: messageId, text: (base + "\n\n— " + (r.ok ? (r.status === "calling" ? "✅ Calling " + r.contact + " now…" : r.status === "sent" ? "✅ Sent to " + r.contact : "✖ Cancelled") : "⚠️ " + r.error)).slice(0, 4000) }).catch(() => {});
    return answer(r.ok ? (r.status === "calling" ? "Calling now" : r.status === "sent" ? "Sent" : "Cancelled") : r.error, !r.ok);
  }
  const m = String(cq.data || "").match(/^apv:(approve|reject|publish|publishyes|manual|cancel):([0-9a-f-]{36})$/);
  if (!m) return answer("Unknown button.");
  const row = await env.DB.prepare("SELECT * FROM offic8_content WHERE id=?").bind(m[2]).first();
  if (!row) return answer("That item no longer exists.", true);
  const item = contentRow(row);
  const base = String(cq.message?.text || "").split("\n\n— ")[0];
  const edit = (status, keyboard) => telegramApi("editMessageText", env, { chat_id: chatId, message_id: messageId, text: (base + "\n\n— " + status).slice(0, 4000), disable_web_page_preview: true, reply_markup: { inline_keyboard: keyboard } }).catch(() => {});
  if (m[1] === "publish") { await edit("Publish this now" + (item.platform === "facebook" ? " to your Facebook Page" : item.kind === "website" ? " as a website page" : "") + "? It becomes public.", approvalKeyboard(env, item, "confirm")); return answer("Confirm to publish."); }
  if (m[1] === "cancel") { await edit("✅ Approved (not published yet)", approvalKeyboard(env, item, row.status === "approved" ? "approved" : row.status)); return answer("Cancelled."); }
  const action = m[1] === "publishyes" ? "publish" : m[1] === "manual" ? "publish" : m[1];
  const r = await contentAction(env, row, action, { note: "via Telegram", mode: m[1] === "manual" ? "manual" : "auto", origin });
  if (r.status !== 200) { await answer(r.body.error, true); return; }
  const fresh = contentRow(await env.DB.prepare("SELECT * FROM offic8_content WHERE id=?").bind(m[2]).first());
  if (r.body.status === "approved") { await edit("✅ Approved by you. Nothing is public yet.", approvalKeyboard(env, fresh, "approved")); return answer("Approved."); }
  if (r.body.status === "rejected") { await edit("✗ Rejected", []); return answer("Rejected."); }
  const res = r.body.result || {};
  const fbLine = Array.isArray(res.pages) ? (res.scheduled ? " (scheduled for " + res.scheduled + ")" : "") + ": " + res.pages.map(x => (x.ok ? "✓ " : "✗ ") + x.page + (x.ok ? "" : " — " + x.error)).join(", ") : "";
  await edit("🚀 Published" + (res.url ? ": " + origin + res.url : res.target === "facebook" ? " to Facebook" + fbLine : res.manual ? " (marked as posted by you)" : ""), []);
  return answer("Published.");
}
// Telegram messages are sent as plain text: turn markdown into readable plain text.
function telegramPlain(s) {
  return String(s || "").replace(/```[a-z]*\n?/gi, "").replace(/\*\*(.+?)\*\*/g, "$1").replace(/__(.+?)__/g, "$1").replace(/^#{1,6}\s+/gm, "").replace(/^\s*[-*_]{3,}\s*$/gm, "").replace(/^\|?\s*:?-{3,}.*$/gm, "").replace(/^\|(.+)\|\s*$/gm, (m, row) => row.split("|").map(c => c.trim()).filter(Boolean).join(" · ")).replace(/\[([^\]]+)\]\((https?:[^)]+)\)/g, "$1: $2").replace(/\n{3,}/g, "\n\n").trim();
}
async function telegramSend(env, text, chatId = null) {
  const tg = await getSetting(env, "telegram", {}, true) || {};
  const to = chatId || tg.chatId;
  if (!to || !env.TELEGRAM_BOT_TOKEN) return false;
  const s = String(text || "");
  for (let i = 0; i < s.length && i < 16000; i += 3900) await telegramApi("sendMessage", env, { chat_id: to, text: s.slice(i, i + 3900), disable_web_page_preview: true });
  return true;
}
function telegramHelp() {
  return "OFFIC8 on Telegram\n\nJust type to talk to the Secretary. To talk to another agent, start with its name:\n" + [...AGENTS].map(id => "/" + id + " — " + agentName(id)).join("\n") + "\n\nExample: /analyst compare 3 coffee suppliers in Batangas\n🎤 You can also send a voice message (say \"Analyst, …\" to reach another agent).\n/voice on · auto · off — voice replies\n/report — latest morning report";
}
function telegramTarget(text) {
  const m = String(text).match(/^\/?([A-Za-z_-]+)(?:@\w+)?[:,]?\s*([\s\S]*)$/);
  if (m && text.startsWith("/")) {
    const key = m[1].toLowerCase();
    const id = [...AGENTS].find(a => a === key || agentName(a).toLowerCase().replace(/\s+/g, "") === key || (key === "social" && a === "social") || (key === "health" && a === "health"));
    return { agent: id || null, message: m[2].trim() };
  }
  const named = String(text).match(/^([A-Za-z ]{3,30})[:,]\s*([\s\S]+)$/);
  if (named) { const key = named[1].toLowerCase().replace(/\s+/g, ""); const id = [...AGENTS].find(a => a === key || agentName(a).toLowerCase().replace(/\s+/g, "") === key); if (id) return { agent: id, message: named[2].trim() }; }
  return { agent: AGENTS.has("secretary") ? "secretary" : [...AGENTS][0], message: String(text).trim() };
}
async function telegramSendAudio(env, chatId, agent, a) {
  const ext = a.type === "audio/wav" ? "wav" : a.type === "audio/mpeg" ? "mp3" : "ogg";
  const attempts = a.type === "audio/ogg" ? [["sendVoice", "voice"], ["sendAudio", "audio"], ["sendDocument", "document"]] : [["sendAudio", "audio"], ["sendDocument", "document"]];
  for (const [method, field] of attempts) {
    const form = new FormData();
    form.append("chat_id", String(chatId));
    if (method === "sendAudio") { form.append("title", agentName(agent) + " — voice reply"); form.append("performer", "OFFIC8"); }
    form.append(field, new Blob([a.bytes], { type: a.type }), agentName(agent).replace(/\s+/g, "-") + "-reply." + ext);
    const res = await fetch("https://api.telegram.org/bot" + env.TELEGRAM_BOT_TOKEN + "/" + method, { method: "POST", body: form, signal: AbortSignal.timeout(60000) });
    const d = await res.json().catch(() => ({}));
    if (d.ok) return true;
  }
  throw new Error("Telegram did not accept the audio file.");
}
async function telegramSendFile(env, chatId, agent, f) {
  const m = String(f.url || "").match(/^\/api\/work-files\/([^/]+)\/([^/?#]+)/);
  if (!m) throw new Error("not a stored file");
  const obj = await env.BUCKET.get("work-files/" + decodeURIComponent(m[1]) + "/" + decodeURIComponent(m[2]));
  if (!obj) throw new Error("file not found");
  const type = obj.httpMetadata?.contentType || f.mime || "application/octet-stream";
  const name = obj.customMetadata?.fileName || f.name || "file";
  const kind = /^image\//.test(type) ? ["sendPhoto", "photo"] : /^audio\//.test(type) ? ["sendAudio", "audio"] : /^video\//.test(type) ? ["sendVideo", "video"] : ["sendDocument", "document"];
  const form = new FormData();
  form.append("chat_id", String(chatId));
  form.append("caption", agentName(agent) + ": " + name);
  form.append(kind[1], new Blob([await obj.arrayBuffer()], { type }), name);
  const res = await fetch("https://api.telegram.org/bot" + env.TELEGRAM_BOT_TOKEN + "/" + kind[0], { method: "POST", body: form, signal: AbortSignal.timeout(60000) });
  const d = await res.json().catch(() => ({}));
  if (!d.ok) throw new Error(String(d.description || res.status).slice(0, 120));
}
async function telegramSecret(env) { return (await hmac(env.TELEGRAM_BOT_TOKEN, "offic8-telegram-webhook")).replace(/[^A-Za-z0-9_-]/g, "").slice(0, 64); }
async function telegramRoutes(request, env, url) {
  const path = url.pathname;
  if (path === "/api/telegram/webhook" && request.method === "POST") {
    if (!env.TELEGRAM_BOT_TOKEN) return json({ ok: true });
    if (request.headers.get("X-Telegram-Bot-Api-Secret-Token") !== await telegramSecret(env)) return json({ error: "Forbidden" }, 403);
    let u = {}; try { u = await request.json(); } catch {}
    if (u.callback_query) { await telegramApprovalButton(env, u.callback_query, url.origin).catch(error => console.error("Telegram button failed", String(error?.message || error))); return json({ ok: true }); }
    const msg = u.message || u.edited_message; const chatId = msg?.chat?.id; let text = String(msg?.text || msg?.caption || "").trim();
    const voiceFile = msg?.voice || msg?.audio || msg?.video_note || null;
    if (!chatId) return json({ ok: true });
    const tg = await getSetting(env, "telegram", {}, true) || {};
    if (String(tg.chatId) !== String(chatId)) { const handled = await telegramContactMessage(env, u, msg, chatId, text, tg); if (handled) return json({ ok: true }); }
    const m = text.match(/^\/(?:start|link)\s+(\S+)/);
    if (m) {
      if (tg.pairCode && m[1] === tg.pairCode && Date.now() < Number(tg.pairExpires || 0)) {
        await putSetting(env, "telegram", { chatId, chatName: [msg.chat.first_name, msg.chat.last_name].filter(Boolean).join(" ") || msg.chat.title || msg.chat.username || String(chatId), linkedAt: new Date().toISOString() });
        await telegramSend(env, "✅ Linked to OFFIC8. The Secretary will send the morning report here, and you can chat with the agents.\n\n" + telegramHelp(), chatId);
      } else await telegramApi("sendMessage", env, { chat_id: chatId, text: "That link code is wrong or expired. Open OFFIC8 Settings › API Management › Telegram and press Link again." }).catch(() => {});
      return json({ ok: true });
    }
    if (String(tg.chatId) !== String(chatId)) { await telegramApi("sendMessage", env, { chat_id: chatId, text: "This bot is private to its OFFIC8 owner." }).catch(() => {}); return json({ ok: true }); }
    // Telegram re-sends an update if we are slow; handle each update_id once.
    const seen = await getSetting(env, "telegram-last-update", 0, true);
    if (Number(u.update_id) <= Number(seen || 0)) return json({ ok: true });
    await putSetting(env, "telegram-last-update", Number(u.update_id) || 0);
    if (/^\/voice\b/.test(text)) {
      const mode = (text.match(/^\/voice\s+(on|off|auto|always)/i)?.[1] || "").toLowerCase().replace("on", "always");
      if (mode) await putSetting(env, "telegram", { ...tg, voiceReplies: mode });
      const cur = mode || tg.voiceReplies || "auto";
      await telegramSend(env, "🔊 Voice replies: " + ({ auto: "AUTO (agents answer with voice when you send a voice message)", always: "ON (every reply also comes as voice)", off: "OFF (text only)" }[cur]) + "\nChange with /voice on · /voice auto · /voice off");
      return json({ ok: true });
    }
    let viaVoice = false;
    if (voiceFile) {
      await telegramApi("sendChatAction", env, { chat_id: chatId, action: "typing" }).catch(() => {});
      try {
        if (Number(voiceFile.file_size || 0) > 20 * 1024 * 1024) throw new Error("That recording is too long.");
        const f = await telegramApi("getFile", env, { file_id: voiceFile.file_id });
        const res = await fetch("https://api.telegram.org/file/bot" + env.TELEGRAM_BOT_TOKEN + "/" + f.file_path, { signal: AbortSignal.timeout(30000) });
        if (!res.ok) throw new Error("Could not download the voice message.");
        const heard = await transcribeAudio(env, new Uint8Array(await res.arrayBuffer()), voiceFile.mime_type || (msg.video_note ? "video/mp4" : "audio/ogg"));
        text = (text ? text + " " : "") + heard.text;
        viaVoice = true;
        await telegramSend(env, "🎤 You said: " + heard.text);
      } catch (error) { await telegramSend(env, "⚠️ " + String(error.message || error).slice(0, 400)); return json({ ok: true }); }
    }
    if (/^\/report/.test(text)) { const r = await env.DB.prepare("SELECT * FROM offic8_reports ORDER BY run_date DESC LIMIT 1").first().catch(() => null); await telegramSend(env, r ? "☀️ Latest morning report (" + r.run_date + ")\n\n" + r.text : "No morning report yet."); return json({ ok: true }); }
    if (!text || /^\/(help|start|agents)\b/.test(text)) { await telegramSend(env, telegramHelp()); return json({ ok: true }); }
    const { agent, message } = telegramTarget(text);
    if (!agent) { await telegramSend(env, "I don't know that agent.\n\n" + telegramHelp()); return json({ ok: true }); }
    if (!message) { await telegramSend(env, "Write your message after the agent name, e.g. /" + agent + " hello"); return json({ ok: true }); }
    await telegramApi("sendChatAction", env, { chat_id: chatId, action: "typing" }).catch(() => {});
    try {
      const res = await chat(new Request("https://offic8.internal/api/chat/" + agent, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ text: message, channel: "telegram" }) }), env, agent);
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || "The agent could not reply.");
      const tasks = Array.isArray(data.tasks) && data.tasks.length ? "\n\n📋 " + data.tasks.map(t => agentName(t.agent_id || t.agent || "") + (t.ok === false ? " ✗" : " ✓")).join(", ") : "";
      await telegramSend(env, "💬 " + agentName(agent) + ":\n" + telegramPlain(data.reply || "(no text reply)") + tasks);
      const voiceMode = tg.voiceReplies || "auto";
      if (data.reply && (voiceMode === "always" || (voiceMode === "auto" && (viaVoice || data.common_reply)))) {
        await telegramApi("sendChatAction", env, { chat_id: chatId, action: "record_voice" }).catch(() => {});
        try { const a = await speakReply(env, agent, data.reply, { format: "voice-note" }); await telegramSendAudio(env, chatId, agent, a); }
        catch (error) { await telegramSend(env, "(Voice reply failed: " + String(error.message || error).slice(0, 160) + ")"); }
      }
      for (const f of (data.attachments || []).slice(0, 5)) await telegramSendFile(env, chatId, agent, f).catch(err => telegramSend(env, "📎 " + (f.name || "file") + " is in the agent's Files tab (could not send: " + err.message + ")"));
    } catch (error) { await telegramSend(env, "⚠️ " + agentName(agent) + ": " + String(error.message || error).slice(0, 300)); }
    return json({ ok: true });
  }
  const e = await adminRequired(request, env); if (e) return e;
  if (path === "/api/telegram" && request.method === "GET") {
    const tg = await getSetting(env, "telegram", {}, true) || {};
    let bot = null; if (env.TELEGRAM_BOT_TOKEN) { try { bot = await telegramApi("getMe", env); } catch (err) { bot = { error: err.message }; } }
    return json({ cloudTts: Boolean(env.GOOGLE_TTS_API_KEY), hasToken: Boolean(env.TELEGRAM_BOT_TOKEN), bot: bot && { username: bot.username, error: bot.error }, linked: Boolean(tg.chatId), chatName: tg.chatName || null, linkedAt: tg.linkedAt || null });
  }
  if (path === "/api/telegram/link" && request.method === "POST") {
    if (!env.TELEGRAM_BOT_TOKEN) return json({ error: "Add the TELEGRAM_BOT_TOKEN secret to the offic8 Worker first." }, 400);
    const me = await telegramApi("getMe", env);
    await telegramApi("setWebhook", env, { url: url.origin + "/api/telegram/webhook", secret_token: await telegramSecret(env), allowed_updates: ["message", "callback_query"] });
    const code = Array.from(crypto.getRandomValues(new Uint8Array(6)), x => (x % 36).toString(36)).join("").toUpperCase();
    const cur = await getSetting(env, "telegram", {}, true) || {};
    await putSetting(env, "telegram", { ...cur, pairCode: code, pairExpires: Date.now() + 15 * 60000 });
    return json({ ok: true, username: me.username, code, link: "https://t.me/" + me.username + "?start=" + code });
  }
  if (path === "/api/telegram/test" && request.method === "POST") {
    try { const ok = await telegramSend(env, "👋 Test message from OFFIC8. Telegram is working."); return ok ? json({ ok: true }) : json({ error: "Telegram is not linked yet." }, 400); }
    catch (err) { return json({ error: err.message }, 502); }
  }
  if (path === "/api/telegram/unlink" && request.method === "POST") { await putSetting(env, "telegram", {}); return json({ ok: true }); }
  return json({ error: "Not found." }, 404);
}


// ---------- AI "energy": free-tier usage per model (Groq headers + our own daily counts) ----------
// Groq sends x-ratelimit-* headers on every reply: requests = per day (RPD), tokens = per minute (TPM),
// with the time until each refills. Gemini sends none; its daily quota resets at midnight Pacific time.
let aiUsageReady = false;
const aiUsageMem = new Map();
function rlSeconds(v) {
  const s = String(v || "").trim(); if (!s) return null;
  let t = 0, hit = false;
  for (const m of s.matchAll(/([\d.]+)\s*(ms|h|m|s)/g)) { hit = true; const n = Number(m[1]); t += m[2] === "h" ? n * 3600 : m[2] === "m" ? n * 60 : m[2] === "ms" ? n / 1000 : n; }
  return hit ? t : (Number.isFinite(Number(s)) ? Number(s) : null);
}
function dayIn(tz, d = new Date()) { return new Intl.DateTimeFormat("en-CA", { timeZone: tz, year: "numeric", month: "2-digit", day: "2-digit" }).format(d); }
async function recordAiUsage(env, path, body, res) {
  const provider = String(path).startsWith("groq/") ? "groq" : /google-ai-studio/.test(path) ? "gemini" : null;
  if (!provider) return;
  let model = "";
  try { model = typeof FormData !== "undefined" && body instanceof FormData ? String(body.get("model") || "") : String(body?.model || ""); } catch {}
  if (!model) { const m = String(path).match(/models\/([^:/]+)/); model = m ? m[1] : "unknown"; }
  model = model.replace(/^google-ai-studio\//, "");
  if (!aiUsageReady) { await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_ai_usage (key TEXT PRIMARY KEY, data TEXT NOT NULL, updated_at TEXT NOT NULL)").run(); aiUsageReady = true; }
  const key = provider + "|" + model, now = Date.now();
  let u = aiUsageMem.get(key);
  if (!u) { const row = await env.DB.prepare("SELECT data FROM offic8_ai_usage WHERE key=?").bind(key).first(); try { u = row ? JSON.parse(row.data) : null; } catch { u = null; } }
  u = u || { provider, model };
  const day = dayIn(provider === "gemini" ? "America/Los_Angeles" : "Asia/Manila");
  if (u.day !== day) { u.day = day; u.today = 0; u.limited = 0; }
  u.today = (u.today || 0) + 1; u.at = now;
  const h = n => res.headers.get(n);
  if (h("x-ratelimit-limit-requests")) {
    u.rpd = { limit: Number(h("x-ratelimit-limit-requests")), remaining: Number(h("x-ratelimit-remaining-requests")), resetAt: now + 1000 * (rlSeconds(h("x-ratelimit-reset-requests")) || 0) };
    u.tpm = { limit: Number(h("x-ratelimit-limit-tokens")), remaining: Number(h("x-ratelimit-remaining-tokens")), resetAt: now + 1000 * (rlSeconds(h("x-ratelimit-reset-tokens")) || 0) };
    u.headersAt = now;
  }
  if (res.status === 429) { u.limited = (u.limited || 0) + 1; u.last429 = now; const ra = rlSeconds(h("retry-after")); u.retryAt = ra ? now + ra * 1000 : null; }
  aiUsageMem.set(key, u);
  await env.DB.prepare("INSERT INTO offic8_ai_usage (key,data,updated_at) VALUES (?,?,?) ON CONFLICT(key) DO UPDATE SET data=excluded.data, updated_at=excluded.updated_at").bind(key, JSON.stringify(u), new Date(now).toISOString()).run();
}
function nextPacificMidnight(now = Date.now()) {
  // Find the next instant where the Pacific date changes (handles daylight saving).
  const today = dayIn("America/Los_Angeles", new Date(now));
  let lo = now, hi = now + 26 * 3600000;
  while (hi - lo > 60000) { const mid = Math.floor((lo + hi) / 2); if (dayIn("America/Los_Angeles", new Date(mid)) === today) lo = mid; else hi = mid; }
  return hi;
}
async function aiHealth(env) {
  await ensureTables(env);
  if (!aiUsageReady) { await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_ai_usage (key TEXT PRIMARY KEY, data TEXT NOT NULL, updated_at TEXT NOT NULL)").run(); aiUsageReady = true; }
  const rows = (await env.DB.prepare("SELECT data FROM offic8_ai_usage ORDER BY updated_at DESC LIMIT 30").all()).results || [];
  const models = (await env.DB.prepare("SELECT alias,name,provider,model FROM offic8_models").all().catch(() => ({ results: [] }))).results || [];
  let mainKey = "";
  try { const rt = await agentRuntime(env, "secretary"); const m = rt.chat[0] && models.find(x => x.alias === rt.chat[0]); if (m) mainKey = (m.provider === "google-ai-studio" ? "gemini" : m.provider) + "|" + m.model; } catch {}
  const now = Date.now(), out = [];
  for (const r of rows) {
    let u; try { u = JSON.parse(r.data); } catch { continue; }
    const day = dayIn(u.provider === "gemini" ? "America/Los_Angeles" : "Asia/Manila");
    const reg = models.find(x => x.model === u.model && (x.provider === u.provider || (u.provider === "gemini" && x.provider === "google-ai-studio")));
    const fresh = v => v && (v.resetAt > now ? v : { ...v, remaining: v.limit, resetAt: null, refilled: true });
    out.push({
      key: u.provider + "|" + u.model, provider: u.provider, model: u.model, name: reg?.name || u.model, main: mainKey === u.provider + "|" + u.model,
      today: u.day === day ? u.today || 0 : 0, limitedToday: u.day === day ? u.limited || 0 : 0, lastUsed: u.at || null,
      requestsPerDay: u.rpd ? fresh(u.rpd) : null, tokensPerMinute: u.tpm ? fresh(u.tpm) : null,
      retryAt: u.retryAt && u.retryAt > now ? u.retryAt : null,
      dailyResetAt: u.provider === "gemini" ? nextPacificMidnight(now) : null
    });
  }
  out.sort((a, b) => (b.main - a.main) || ((b.lastUsed || 0) - (a.lastUsed || 0)));
  return { now, models: out };
}
// ---------- Secretary quick replies (OFFIC8 Go) ----------
// Small talk gets an instant, ready-made answer: no AI call (saves AI energy), and the voice clip is cached in R2
// after the first time, so it plays at once. The text shown and the words spoken are exactly the same.
const QUICK_LINES = {
  morning: ["Good morning, {name}! The coffee's ready. What are we working on today?", "Morning, {name}! I've got my notebook open. Where do we start?", "Good morning! I hope you slept well, {name}. I'm ready when you are."],
  afternoon: ["Good afternoon, {name}! How can I help?", "Hi {name}! Ready when you are.", "Good afternoon! What can I do for you, {name}?"],
  evening: ["Good evening, {name}. Still working? I'm here.", "Evening, {name}! Let's wrap up today together.", "Hi {name}! How was your day?"],
  late: ["It's late, {name}. Let's keep it quick so you can rest.", "Still up, {name}? I'm here if you need me."],
  howareyou: ["I'm doing great and ready to work! How about you, {name}?", "All good here! The café smells like fresh coffee today.", "I'm fine, thank you for asking! What can I do for you?"],
  thanks: ["You're welcome, {name}!", "Anytime! That's what I'm here for.", "Happy to help, {name}!"],
  who: ["I'm your Secretary. I keep the office running and pass work to the right teammate.", "I'm the Secretary, your chief coordinator. Tell me what you need and I'll get it done."],
  help: ["I can write documents and reports, read your files and photos, record and transcribe meetings, look things up, and pass work to the team. Just tell me what you need."],
  bye: ["See you later, {name}! I'll keep things running.", "Take care, {name}!", "Bye for now! Call me anytime."],
  byeNight: ["Good night, {name}. Rest well!", "Sleep well, {name}! I'll keep watch over the office.", "Good night! See you tomorrow, {name}."],
  ok: ["Great!", "Alright! Just call me if you need anything.", "Noted, {name}!"],
  compliment: ["Aww, thank you, {name}! You're making me blush.", "Thank you! I'm just doing my best for you.", "That's so kind of you, {name}!"],
  there: ["I'm here, {name}! What do you need?", "Yes, I'm right here!"],
  time: ["It's {time}, {name}."],
  date: ["Today is {date}."],
  // For the next app version: said at once while the real answer is being prepared.
  ack: ["On it!", "Got it. Give me a moment.", "Sure thing, {name}. Working on it now.", "Let me check that for you.", "Okay! One moment, please."],
  ackDoc: ["I'll prepare that document now.", "Making the report now. This takes a little while.", "Opening my notebook. Writing it up now."],
  ackFile: ["Let me take a look at this.", "Reading it now. One moment."],
  ackSearch: ["Let me look that up.", "Checking the latest for you."],
  ackCreative: ["I'll ask the team to make that.", "Sending this to the creative team now."],
  waiting: ["Still on it. The team is helping.", "Almost there, thanks for waiting!", "This one needs a bit more time. Hang on!"]
};
const QUICK_TAIL = "(?:\\s+(?:secretary|sec|po|there|again|dear|beh|babe|love|ate|miss|ma'?am|everyone|team))?[\\s!.?~,]*$";
const QUICK_RULES = [
  ["greet", new RegExp("^(?:hi+|hello+|hey+|hiya|yo|hoy|good\\s+(?:morning|afternoon|evening|day)|morning|evening|magandang\\s+(?:umaga|hapon|gabi|tanghali)|kumusta|musta)" + QUICK_TAIL, "i")],
  ["howareyou", /^(?:how\s+are\s+you(?:\s+(?:doing|today))?|how'?re\s+you|how'?s\s+it\s+going|how\s+are\s+things|kumusta\s+ka(?:\s+na)?|musta\s+ka)[\s!.?~,]*$/i],
  ["thanks", new RegExp("^(?:thanks+|thank\\s+you(?:\\s+so\\s+much)?|thank\\s+u|ty|tnx|thx|salamat|maraming\\s+salamat)" + QUICK_TAIL, "i")],
  ["who", /^(?:who\s+are\s+you|what\s+are\s+you|what'?s\s+your\s+name|what\s+is\s+your\s+name|sino\s+ka)[\s!.?~,]*$/i],
  ["help", /^(?:what\s+can\s+you\s+do|what\s+do\s+you\s+do|help|ano\s+(?:ang\s+)?kaya\s+mo)[\s!.?~,]*$/i],
  ["bye", new RegExp("^(?:bye+|goodbye|good\\s*night|see\\s+(?:you|ya)(?:\\s+later)?|later|paalam|sige\\s+na)" + QUICK_TAIL, "i")],
  ["time", /^(?:what\s+time\s+is\s+it(?:\s+now)?|what'?s\s+the\s+time|time\s+now|anong\s+oras\s+na)[\s!.?~,]*$/i],
  ["date", /^(?:what'?s?\s+(?:is\s+)?(?:the\s+)?date(?:\s+today)?|what\s+day\s+is\s+(?:it|today)|today'?s\s+date|anong\s+petsa(?:\s+ngayon)?)[\s!.?~,]*$/i],
  ["ok", /^(?:ok+|okay|k|sure|nice|great|cool|good|alright|noted|sige|ayos)[\s!.?~,]*$/i],
  ["compliment", /^(?:(?:you'?re|you\s+are|ur)\s+(?:so\s+)?(?:cute|pretty|beautiful|the\s+best|amazing|awesome|great)|good\s+job|well\s+done|nice\s+work|galing(?:\s+mo)?|ang\s+galing(?:\s+mo)?)[\s!.?~,]*$/i],
  ["there", /^(?:are\s+you\s+there|you\s+there|hello\?+|anyone\s+there|nandiyan\s+ka\s+ba)[\s!.?~,]*$/i]
];
function quickIntent(text) {
  const t = String(text || "").trim();
  if (!t || t.length > 60 || /\n/.test(t)) return null;
  for (const [intent, re] of QUICK_RULES) if (re.test(t)) return intent;
  return null;
}
function quickFill(line, name) {
  const now = new Date();
  const time = new Intl.DateTimeFormat("en-PH", { timeZone: "Asia/Manila", hour: "numeric", minute: "2-digit" }).format(now);
  const date = new Intl.DateTimeFormat("en-PH", { timeZone: "Asia/Manila", weekday: "long", month: "long", day: "numeric", year: "numeric" }).format(now);
  const n = String(name || "").trim() || "boss";
  return line.replace(/\{name\}/g, n).replace(/\{time\}/g, time).replace(/\{date\}/g, date).replace(/,\s*boss!/g, ", boss!");
}
function quickReplyFor(text, name) {
  let intent = quickIntent(text);
  if (!intent) return null;
  if (intent === "greet") {
    const h = Number(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", hour: "numeric", hourCycle: "h23" }).format(new Date()));
    intent = h >= 4 && h < 12 ? "morning" : h >= 12 && h < 18 ? "afternoon" : h >= 18 && h < 23 ? "evening" : "late";
  }
  if (intent === "bye") {
    const h = Number(new Intl.DateTimeFormat("en-US", { timeZone: "Asia/Manila", hour: "numeric", hourCycle: "h23" }).format(new Date()));
    if (/night/i.test(text) || h >= 21 || h < 4) intent = "byeNight";
  }
  const lines = QUICK_LINES[intent];
  return { intent, text: quickFill(lines[Math.floor(Math.random() * lines.length)], name) };
}
// The portable app (/m): one chat per phone, thread id made on the phone ("m-" + random letters/digits).
const PORTABLE_THREAD_RE = /^m-[a-z0-9]{6,24}$/i;
// Voice pack for the portable app: every ready-made line with a link to its clip. The phone downloads them all once
// and plays them from its own storage. Lines whose words change (time, date) are not in the pack: they are spoken live.
const QUICK_LIVE = new Set(["time", "date"]);
// A theme may give the character another voice (?voice=Name): the pack and its clips are then made in that voice.
const THEME_VOICE_RE = /^[A-Za-z][A-Za-z-]{2,30}$/;
async function quickPack(env, agent = "secretary", voiceOverride = "") {
  const name = (await phoneContacts(env).catch(() => ({}))).ownerName;
  const voice = THEME_VOICE_RE.test(voiceOverride) ? voiceOverride : await agentVoice(env, agent);
  const engine = env.GOOGLE_TTS_API_KEY ? "cloud:" + String(env.TTS_LANGUAGE || "en-US") : "gemini";
  const hex = async t => [...new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(t)))].map(b => b.toString(16).padStart(2, "0")).join("");
  const lines = [], seen = new Set();
  for (const [intent, ls] of Object.entries(QUICK_LINES)) {
    if (QUICK_LIVE.has(intent)) continue;
    for (const l of ls) {
      const text = quickFill(l, name);
      const id = await hex(JSON.stringify([agent, voice, engine, speakable(text, 700)]));
      if (seen.has(id)) continue;
      seen.add(id);
      lines.push({ intent, text, id, url: "/api/quick/voice/" + encodeURIComponent(agent) + "/" + id + (voiceOverride && THEME_VOICE_RE.test(voiceOverride) ? "?voice=" + encodeURIComponent(voiceOverride) : "") });
    }
  }
  return { version: (await hex(lines.map(l => l.id).join(","))).slice(0, 16), agent, voice, lines };
}
async function quickApi(request, env, url) {
  if (request.method !== "GET") return json({ error: "Method not allowed." }, 405);
  const pm = url.pathname.match(/^\/api\/quick\/pack(?:\/([a-z0-9_-]+))?$/);
  const vm = url.pathname.match(/^\/api\/quick\/voice\/([a-z0-9_-]+)\/([0-9a-f]{64})$/);
  const agent = pm ? (pm[1] || "secretary") : vm ? vm[1] : "";
  if (!agent || !AGENTS.has(agent)) return json({ error: "Not found." }, 404);
  await ensureTables(env);
  const tv = String(url.searchParams.get("voice") || "");
  const pack = await quickPack(env, agent, THEME_VOICE_RE.test(tv) ? tv : "");
  if (pm) return json(pack);
  const line = pack.lines.find(l => l.id === vm[2]);
  if (!line) return json({ error: "This clip is no longer in the voice pack." }, 404);
  try {
    const a = await speakReply(env, agent, line.text, { voice: pack.voice });
    // The link names the exact words and voice, so the phone may keep it forever.
    return new Response(a.bytes, { headers: { "content-type": a.type, "cache-control": "public, max-age=31536000, immutable" } });
  } catch (error) { return json({ error: String(error.message || error) }, 502); }
}
// Make the voice clips ahead of time so even the first quick reply plays at once.
async function warmQuickVoices(env, agent, name) {
  for (const [k, lines] of Object.entries(QUICK_LINES)) {
    if (QUICK_LIVE.has(k)) continue;
    for (const l of lines) { try { await speakReply(env, agent, quickFill(l, name)); } catch (error) { console.error("Quick voice warm-up stopped:", String(error.message || error)); return; } }
  }
}

// ---------- OFFIC8 Go (Android app): paired devices, Secretary chat on its own thread, files, voice ----------
// The app signs in once with a PIN and then uses a device token (Authorization: Bearer …). Each phone has its own
// conversation "app:secretary:d<device>", separate from the web and Telegram chats.
const APP_AGENT = "secretary";
// The app's character (sprites and voice). The app now ships its own Secretary portraits; set to "barista" to borrow his look and voice.
const APP_FACE = "secretary";
const appFace = () => AGENTS.has(APP_FACE) ? APP_FACE : APP_AGENT;
const APP_SMALL_UPLOAD = 90 * 1024 * 1024;      // one request (Workers free plan accepts 100 MB bodies)
const APP_MAX_FILE = 2 * 1024 * 1024 * 1024;     // larger files are sent in parts (R2 multipart)
const APP_FILE_URL_TTL = 12 * 3600;
let appTablesReady = false;
function appCors(request) {
  return { "access-control-allow-origin": request.headers.get("Origin") || "*", "access-control-allow-headers": "authorization, content-type, x-file-name, range", "access-control-allow-methods": "GET, POST, PUT, DELETE, OPTIONS", "access-control-expose-headers": "content-length, content-range, content-type, accept-ranges", "access-control-max-age": "86400", "vary": "Origin" };
}
async function appTables(env) {
  if (appTablesReady) return;
  await ensureTables(env);
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_app_devices (id TEXT PRIMARY KEY, name TEXT, token_hash TEXT NOT NULL UNIQUE, created_at TEXT NOT NULL, last_seen TEXT)").run();
  // Which files belong to which phone: each phone only sees what it uploaded or what was made for it.
  await env.DB.prepare("CREATE TABLE IF NOT EXISTS offic8_app_files (file_id TEXT PRIMARY KEY, agent TEXT NOT NULL, device_id TEXT NOT NULL, name TEXT, mime TEXT, size INTEGER, created_at TEXT NOT NULL)").run();
  await env.DB.prepare("CREATE INDEX IF NOT EXISTS offic8_app_files_device ON offic8_app_files (device_id, created_at)").run();
  appTablesReady = true;
}
async function appHash(value) { return b64(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(String(value)))); }
async function appDevice(request, env) {
  const m = (request.headers.get("authorization") || "").match(/^Bearer\s+([A-Za-z0-9_-]{20,200})$/);
  if (!m) return null;
  const row = await env.DB.prepare("SELECT id,name,last_seen FROM offic8_app_devices WHERE token_hash=?").bind(await appHash(m[1])).first();
  if (row && (!row.last_seen || Date.now() - Date.parse(row.last_seen) > 300000)) await env.DB.prepare("UPDATE offic8_app_devices SET last_seen=? WHERE id=?").bind(new Date().toISOString(), row.id).run();
  return row || null;
}
async function appSignedUrl(env, origin, agent, id) {
  const e = Math.floor(Date.now() / 1000) + APP_FILE_URL_TTL;
  const s = await hmac(env.OFFIC8_ADMIN_SESSION_SECRET || "offic8", "app-file:" + agent + "/" + id + ":" + e);
  return origin + "/api/app/f/" + encodeURIComponent(agent) + "/" + encodeURIComponent(id) + "?e=" + e + "&s=" + s;
}
// Turn stored /api/work-files/<agent>/<id> links into short-lived links the app can open without a cookie.
async function appSignAttachments(env, origin, list) {
  if (!Array.isArray(list)) return [];
  const out = [];
  for (const a of list) {
    if (!a || typeof a.url !== "string") continue;
    const m = a.url.match(/\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})/i);
    out.push(m ? { ...a, url: await appSignedUrl(env, origin, m[1], m[2]), file_id: m[2], agent: m[1] } : (a.url.startsWith("/") ? { ...a, url: origin + a.url } : a));
  }
  return out;
}
async function appSignText(env, origin, text) {
  const re = /\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})/gi, found = new Map();
  for (const m of String(text || "").matchAll(re)) if (!found.has(m[0])) found.set(m[0], await appSignedUrl(env, origin, m[1], m[2]));
  let t = String(text || "");
  for (const [k, v] of found) t = t.split(origin + k).join(v).split(k).join(v);
  return t;
}
async function appOwn(env, device, agent, id, name, mime, size) {
  await env.DB.prepare("INSERT OR IGNORE INTO offic8_app_files (file_id,agent,device_id,name,mime,size,created_at) VALUES (?,?,?,?,?,?,?)").bind(String(id), String(agent), device.id, String(name || id).slice(0, 240), String(mime || "").slice(0, 150), Number(size) || 0, new Date().toISOString()).run();
}
async function appOwned(env, device, id) {
  return /^[0-9a-f-]{36}$/i.test(String(id)) ? await env.DB.prepare("SELECT file_id,agent,name,mime,size,created_at FROM offic8_app_files WHERE file_id=? AND device_id=?").bind(String(id), device.id).first() : null;
}
async function appSaveFile(env, name, type, body) {
  const id = crypto.randomUUID();
  await env.BUCKET.put("work-files/" + APP_AGENT + "/" + id, body, { httpMetadata: { contentType: type || "application/octet-stream" }, customMetadata: { fileName: name, uploadedFrom: "offic8-go" } });
  return id;
}
function appFileName(request, fallback = "file") {
  let name = request.headers.get("x-file-name") || fallback;
  try { name = decodeURIComponent(name); } catch {}
  return name.replace(/[\\/\r\n\0]/g, "_").slice(0, 240) || fallback;
}
async function appApi(request, env, url, ctx) {
  const cors = appCors(request);
  if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
  const res = await appRoute(request, env, url, ctx).catch(error => json({ error: String(error?.message || error).slice(0, 300) }, 500));
  const h = new Headers(res.headers); for (const [k, v] of Object.entries(cors)) h.set(k, v);
  return new Response(res.body, { status: res.status, headers: h });
}
async function appRoute(request, env, url, ctx) {
  await appTables(env);
  const path = url.pathname, method = request.method, origin = url.origin;

  // PIN sign-in: the PIN is the OFFIC8_GO_PIN Worker secret, or the one set on /pair (stored as a hash).
  // 5 wrong PINs lock sign-in for 15 minutes. Each phone gets its own long-lived token, listed on /pair.
  if (path === "/api/app/login" && method === "POST") {
    let b = {}; try { b = await request.json(); } catch {}
    const pin = String(b.pin || "").replace(/\D/g, "");
    const fails = await getSetting(env, "app-pin-fails", {}, true) || {};
    if (fails.until && Date.now() < fails.until) return json({ error: "Too many wrong PINs. Try again in " + Math.ceil((fails.until - Date.now()) / 60000) + " min." }, 429);
    const saved = await getSetting(env, "app-pin", null, true);
    const want = env.OFFIC8_GO_PIN ? await appHash("pin:" + String(env.OFFIC8_GO_PIN).replace(/\D/g, "")) : saved?.hash || null;
    if (!want) return json({ error: "No app PIN yet. Set the OFFIC8_GO_PIN secret on the Worker, or set a PIN on OFFIC8 › /pair." }, 409);
    if (pin.length < 4 || await appHash("pin:" + pin) !== want) {
      const count = (fails.count || 0) + 1;
      await putSetting(env, "app-pin-fails", count >= 5 ? { count: 0, until: Date.now() + 15 * 60000 } : { count });
      await new Promise(r => setTimeout(r, 800));
      return json({ error: count >= 5 ? "Too many wrong PINs. Locked for 15 minutes." : "Wrong PIN." }, 401);
    }
    await putSetting(env, "app-pin-fails", {});
    const token = b64(crypto.getRandomValues(new Uint8Array(32)));
    const id = crypto.randomUUID(), name = String(b.name || "Phone").replace(/[\r\n]/g, " ").trim().slice(0, 40) || "Phone";
    await env.DB.prepare("INSERT INTO offic8_app_devices (id,name,token_hash,created_at,last_seen) VALUES (?,?,?,?,?)").bind(id, name, await appHash(token), new Date().toISOString(), new Date().toISOString()).run();
    ctx.waitUntil(warmQuickVoices(env, appFace(), name).catch(() => {}));
    return json({ ok: true, token, device: { id, name }, origin });
  }
  // Owner side (/pair page, signed in on the web): set the PIN, list and remove phones.
  if (path === "/api/app/pin" && method === "PUT") {
    const authError = await adminRequired(request, env); if (authError) return authError;
    let b = {}; try { b = await request.json(); } catch {}
    const pin = String(b.pin || "").replace(/\D/g, "");
    if (pin.length < 4 || pin.length > 12) return json({ error: "Use 4 to 12 digits (6 or more is safer)." }, 400);
    await putSetting(env, "app-pin", { hash: await appHash("pin:" + pin), at: new Date().toISOString() });
    return json({ ok: true, fromSecret: Boolean(env.OFFIC8_GO_PIN) });
  }
  if (path === "/api/app/pin" && method === "GET") {
    const authError = await adminRequired(request, env); if (authError) return authError;
    const saved = await getSetting(env, "app-pin", null, true);
    return json({ fromSecret: Boolean(env.OFFIC8_GO_PIN), set: Boolean(env.OFFIC8_GO_PIN || saved?.hash), at: saved?.at || null });
  }
  if (path === "/api/app/devices" && method === "GET") {
    const authError = await adminRequired(request, env); if (authError) return authError;
    return json((await env.DB.prepare("SELECT id,name,created_at,last_seen FROM offic8_app_devices ORDER BY created_at DESC").all()).results || []);
  }
  const devDel = path.match(/^\/api\/app\/devices\/([0-9a-f-]{36})$/);
  if (devDel && method === "DELETE") {
    const authError = await adminRequired(request, env); if (authError) return authError;
    await env.DB.prepare("DELETE FROM offic8_app_devices WHERE id=?").bind(devDel[1]).run();
    return json({ ok: true });
  }
  // Signed file links (images, video, audio, PDFs shown in the app). Range requests let videos seek.
  const fm = path.match(/^\/api\/app\/f\/([a-z0-9_-]+)\/([0-9a-f-]{36})$/i);
  if (fm && (method === "GET" || method === "HEAD")) {
    const e = Number(url.searchParams.get("e") || 0), s = url.searchParams.get("s") || "";
    if (!e || e < Date.now() / 1000 || s !== await hmac(env.OFFIC8_ADMIN_SESSION_SECRET || "offic8", "app-file:" + fm[1] + "/" + fm[2] + ":" + e)) return json({ error: "This link has expired." }, 403);
    const key = "work-files/" + fm[1] + "/" + fm[2];
    const obj = method === "HEAD" ? await env.BUCKET.head(key) : await env.BUCKET.get(key, request.headers.has("range") ? { range: request.headers } : {});
    if (!obj) return json({ error: "File not found." }, 404);
    const name = obj.customMetadata?.fileName || "offic8-file";
    const h = { "content-type": obj.httpMetadata?.contentType || "application/octet-stream", "accept-ranges": "bytes", "cache-control": "private, max-age=3600", "content-disposition": (url.searchParams.get("download") ? "attachment" : "inline") + "; filename=\"" + name.replace(/[^\x20-\x7e]|"/g, "_") + "\"; filename*=UTF-8''" + encodeURIComponent(name) };
    if (method === "HEAD") return new Response(null, { headers: { ...h, "content-length": String(obj.size) } });
    if (obj.range && request.headers.has("range")) {
      const off = obj.range.offset ?? (obj.range.suffix != null ? obj.size - obj.range.suffix : 0);
      const len = obj.range.length ?? (obj.size - off);
      return new Response(obj.body, { status: 206, headers: { ...h, "content-range": "bytes " + off + "-" + (off + len - 1) + "/" + obj.size, "content-length": String(len) } });
    }
    return new Response(obj.body, { headers: { ...h, "content-length": String(obj.size) } });
  }

  // The Secretary's sprite sheets (same images as the office map), with CORS so the app can cache them.
  const sp = path.match(/^\/api\/app\/sprite\/([a-z-]+)$/);
  if (sp && method === "GET") { const who = url.searchParams.get("a") === APP_AGENT ? APP_AGENT : appFace(); return spriteApi(request, env, who, sp[1]); }
  // Everything below needs a paired device.
  const device = await appDevice(request, env);
  if (!device) return json({ error: "This phone is signed out (or was removed on /pair). Enter the PIN again." }, 401);
  // Each person (phone) has their own conversation with the Secretary.
  const thread = "d" + device.id.slice(0, 8), conv = "app:" + APP_AGENT + ":" + thread;

  if (path === "/api/app/me" && method === "GET") {
    let sprites = {};
    try {
      const o = await firstR2Object(env.BUCKET, SPRITE_CONFIG_KEYS, key => key.endsWith("sprite-config.json"));
      const all = o ? await o.json() : {};
      const face = Object.keys(all?.[appFace()] || {}).length ? appFace() : APP_AGENT, cfg = all?.[face] || {};
      for (const [act, c] of Object.entries(cfg)) if (c && typeof c === "object") sprites[act] = { frameW: +c.frameW || 0, frameH: +c.frameH || 0, frames: +c.frames || 0, fps: +c.fps || 8, facing: c.facing === "right" ? "right" : "left", url: origin + "/api/app/sprite/" + act + "?a=" + face };
    } catch {}
    const info = AGENT_INFO.get(APP_AGENT) || {};
    return json({ ok: true, device: { id: device.id, name: device.name }, origin, face: { id: appFace(), name: agentName(appFace()) }, health: await aiHealth(env).catch(() => null), agent: { id: APP_AGENT, name: agentName(APP_AGENT), title: info.title || "Secretary", color: info.color || "#c0607a" }, sprites, limits: { smallUpload: APP_SMALL_UPLOAD, maxFile: APP_MAX_FILE, transcribeChunk: 20 * 1024 * 1024 } });
  }
  if (path === "/api/app/unpair" && method === "POST") {
    await env.DB.prepare("DELETE FROM offic8_app_devices WHERE id=?").bind(device.id).run();
    return json({ ok: true });
  }
  if (path === "/api/app/messages" && method === "GET") {
    const limit = Math.max(1, Math.min(300, Number(url.searchParams.get("limit")) || 120));
    const rows = ((await env.DB.prepare("SELECT id,sender,text,attachments,created_at FROM offic8_messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT ?").bind(conv, limit).all()).results || []).reverse();
    const out = [];
    for (const r of rows) { let a = null; try { a = r.attachments ? JSON.parse(r.attachments) : null; } catch {} out.push({ id: r.id, mine: r.sender === "you", text: await appSignText(env, origin, r.text), at: r.created_at, attachments: await appSignAttachments(env, origin, a) }); }
    return json(out);
  }
  if (path === "/api/app/messages" && method === "DELETE") {
    await env.DB.batch([env.DB.prepare("DELETE FROM offic8_messages WHERE conversation_id=?").bind(conv), env.DB.prepare("DELETE FROM offic8_conversations WHERE id=?").bind(conv)]);
    return json({ ok: true });
  }
  if (path === "/api/app/chat" && method === "POST") {
    let b = {}; try { b = await request.json(); } catch {}
    const text = String(b.text || "").trim().slice(0, 32000);
    if (!text) return json({ error: "Say or type something first." }, 400);
    // Small talk: instant ready-made answer, saved to the conversation like any other reply.
    const quick = !(Array.isArray(b.file_ids) && b.file_ids.length) && quickReplyFor(text, device.name);
    if (quick) {
      const t0 = Date.now();
      await postMessage(env, { kind: "app", members: ["you", APP_AGENT], sender: "you", recipient: APP_AGENT, text, at: new Date(t0).toISOString(), title: "OFFIC8 Go", conv });
      await postMessage(env, { kind: "app", members: ["you", APP_AGENT], sender: APP_AGENT, recipient: "you", text: quick.text, at: new Date(t0 + 1).toISOString(), title: "OFFIC8 Go", conv });
      return json({ reply: quick.text, say: quick.text, quick: quick.intent, attachments: [], tasks: [] });
    }
    // Attached files (uploaded first): the Secretary gets their links, and the readable text of each (within budget).
    const ids = (Array.isArray(b.file_ids) ? b.file_ids : []).map(String).filter(x => /^[0-9a-f-]{36}$/i.test(x)).slice(0, 8);
    const parts = [], userAtt = []; let budget = 14000;
    for (const fid of ids) {
      const own = await appOwned(env, device, fid);
      if (!own) continue;
      const obj = await env.BUCKET.get("work-files/" + own.agent + "/" + fid);
      if (!obj) continue;
      const name = obj.customMetadata?.fileName || fid, type = obj.httpMetadata?.contentType || "", link = "/api/work-files/" + own.agent + "/" + fid;
      userAtt.push({ kind: /^image\//.test(type) ? "image" : /^audio\//.test(type) ? "audio" : /^video\//.test(type) ? "video" : "file", id: fid, name, mime: type, size: obj.size, url: link });
      let body = "";
      if (budget > 500 && obj.size < 25 * 1024 * 1024 && !/^(audio|video)\//.test(type)) {
        try { body = type.startsWith("text/") || TEXT_FILE_RE.test(name) ? await obj.text() : await fileAsText(env, APP_AGENT, new Uint8Array(await obj.arrayBuffer()), name, type); }
        catch (error) { body = "(could not read it: " + String(error.message || error).slice(0, 120) + ")"; }
      }
      const cut = String(body || "").slice(0, budget); budget -= cut.length;
      parts.push("--- FILE: " + name + " (" + link + ")" + (/\.(xlsx|xlsm|csv)$/i.test(name) ? " — for a report on this spreadsheet use make_workbook_report with this link" : "") + " ---" + (cut ? "\n" + cut + (cut.length < String(body).length ? "\n…(shortened)" : "") : ""));
    }
    const context = "(Sent from the OFFIC8 Go app by " + device.name + ".)" + (parts.length ? "\n\nATTACHED FILES (saved in your Files):\n" + parts.join("\n\n") : "");
    const inner = new Request(origin + "/api/chat/" + APP_AGENT, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ text, channel: "app", thread, context, user_attachments: userAtt }) });
    const r = await chat(inner, env, APP_AGENT);
    const d = await r.json().catch(() => ({}));
    if (!r.ok) return json({ error: d.error || "The Secretary could not reply." }, r.status);
    // Files made for this phone (documents, images…) are listed in this phone's Files.
    for (const a of Array.isArray(d.attachments) ? d.attachments : []) {
      const m = typeof a?.url === "string" && a.url.match(/\/api\/work-files\/([a-z0-9_-]+)\/([0-9a-f-]{36})/i);
      if (m) await appOwn(env, device, m[1], m[2], a.name || a.caption, a.mime, a.size).catch(() => {});
    }
    return json({ reply: await appSignText(env, origin, d.reply), say: speakable(d.reply, 1500), attachments: await appSignAttachments(env, origin, d.attachments), tasks: d.tasks || [], used_backup_model: d.used_backup_model, model: d.model, health: await aiHealth(env).catch(() => null) });
  }
  if (path === "/api/app/files" && method === "GET") {
    const rows = (await env.DB.prepare("SELECT file_id,agent,name,mime,size,created_at FROM offic8_app_files WHERE device_id=? ORDER BY created_at DESC LIMIT 300").bind(device.id).all()).results || [];
    const out = [];
    for (const r of rows) out.push({ id: r.file_id, agent: r.agent, name: r.name || r.file_id, mime: r.mime || "", size: r.size || 0, uploaded: r.created_at, fromApp: true, url: await appSignedUrl(env, origin, r.agent, r.file_id) });
    return json(out);
  }
  // Text view of Word, Excel, PowerPoint and other files (the app cannot render Office files itself).
  const tx = path.match(/^\/api\/app\/text\/([0-9a-f-]{36})$/);
  if (tx && method === "GET") {
    const own = await appOwned(env, device, tx[1]);
    const obj = own && await env.BUCKET.get("work-files/" + own.agent + "/" + tx[1]);
    if (!obj) return json({ error: "File not found." }, 404);
    if (obj.size > 40 * 1024 * 1024) return json({ error: "This file is too big to read here. Open it instead." }, 413);
    const name = obj.customMetadata?.fileName || tx[1], type = obj.httpMetadata?.contentType || "";
    try { const text = type.startsWith("text/") || TEXT_FILE_RE.test(name) ? await obj.text() : await fileAsText(env, own.agent, new Uint8Array(await obj.arrayBuffer()), name, type); return json({ name, text: String(text || "").slice(0, 200000) }); }
    catch (error) { return json({ error: "Could not read it here: " + String(error.message || error).slice(0, 200) }, 422); }
  }
  const fd = path.match(/^\/api\/app\/files\/([0-9a-f-]{36})$/);
  if (fd && method === "DELETE") {
    const own = await appOwned(env, device, fd[1]);
    if (!own) return json({ error: "File not found." }, 404);
    await env.BUCKET.delete("work-files/" + own.agent + "/" + fd[1]);
    await env.DB.prepare("DELETE FROM offic8_app_files WHERE file_id=?").bind(fd[1]).run();
    return json({ ok: true });
  }
  // Uploads: up to 90 MB in one request; bigger files in parts (start → part… → complete), up to 2 GB.
  if (path === "/api/app/upload" && method === "POST") {
    const size = Number(request.headers.get("content-length") || 0);
    if (!size) return json({ error: "The file is empty." }, 400);
    if (size > APP_SMALL_UPLOAD) return json({ error: "Send files over 90 MB in parts." }, 413);
    const name = appFileName(request), type = (request.headers.get("content-type") || "application/octet-stream").split(";")[0].slice(0, 150);
    const id = await appSaveFile(env, name, type, request.body);
    await appOwn(env, device, APP_AGENT, id, name, type, size);
    return json({ ok: true, file: { id, name, mime: type, size, url: await appSignedUrl(env, origin, APP_AGENT, id) } });
  }
  if (path === "/api/app/upload/start" && method === "POST") {
    let b = {}; try { b = await request.json(); } catch {}
    const size = Number(b.size || 0);
    if (!size || size > APP_MAX_FILE) return json({ error: "Files can be up to 2 GB." }, 413);
    const name = String(b.name || "file").replace(/[\\/\r\n\0]/g, "_").slice(0, 240), type = String(b.type || "application/octet-stream").split(";")[0].slice(0, 150);
    const id = crypto.randomUUID();
    const up = await env.BUCKET.createMultipartUpload("work-files/" + APP_AGENT + "/" + id, { httpMetadata: { contentType: type }, customMetadata: { fileName: name, uploadedFrom: "offic8-go" } });
    return json({ ok: true, id, uploadId: up.uploadId, partSize: 50 * 1024 * 1024 });
  }
  if (path === "/api/app/upload/part" && method === "PUT") {
    const id = url.searchParams.get("id") || "", uploadId = url.searchParams.get("uploadId") || "", n = Number(url.searchParams.get("n") || 0);
    if (!/^[0-9a-f-]{36}$/i.test(id) || !uploadId || !(n >= 1 && n <= 10000)) return json({ error: "Bad upload part." }, 400);
    if (Number(request.headers.get("content-length") || 0) > APP_SMALL_UPLOAD) return json({ error: "Each part must be 90 MB or less." }, 413);
    const part = await env.BUCKET.resumeMultipartUpload("work-files/" + APP_AGENT + "/" + id, uploadId).uploadPart(n, request.body);
    return json({ ok: true, partNumber: part.partNumber, etag: part.etag });
  }
  if ((path === "/api/app/upload/complete" || path === "/api/app/upload/abort") && method === "POST") {
    let b = {}; try { b = await request.json(); } catch {}
    const id = String(b.id || ""); if (!/^[0-9a-f-]{36}$/i.test(id) || !b.uploadId) return json({ error: "Bad upload." }, 400);
    const up = env.BUCKET.resumeMultipartUpload("work-files/" + APP_AGENT + "/" + id, String(b.uploadId));
    if (path.endsWith("/abort")) { await up.abort(); return json({ ok: true }); }
    const parts = (Array.isArray(b.parts) ? b.parts : []).map(p => ({ partNumber: Number(p.partNumber), etag: String(p.etag) })).sort((x, y) => x.partNumber - y.partNumber);
    const obj = await up.complete(parts);
    await appOwn(env, device, APP_AGENT, id, obj.customMetadata?.fileName || id, obj.httpMetadata?.contentType || "", obj.size);
    return json({ ok: true, file: { id, name: obj.customMetadata?.fileName || id, mime: obj.httpMetadata?.contentType || "", size: obj.size, url: await appSignedUrl(env, origin, APP_AGENT, id) } });
  }
  // Voice: transcribe one recording piece (the app records long sessions in ~5-minute pieces), and speak replies.
  if (path === "/api/app/transcribe" && method === "POST") {
    const bytes = new Uint8Array(await request.arrayBuffer());
    try { return json(await transcribeAudio(env, bytes, request.headers.get("content-type") || "audio/webm")); }
    catch (error) { return json({ error: String(error.message || error) }, 502); }
  }
  if (path === "/api/app/speak" && method === "POST") {
    let b = {}; try { b = await request.json(); } catch {}
    try { const a = await speakReply(env, appFace(), String(b.text || "").slice(0, 1500), { max: 1500 }); return new Response(a.bytes, { headers: { "content-type": a.type, "cache-control": "no-store" } }); }
    catch (error) { return json({ error: String(error.message || error) }, 502); }
  }
  // Finished background videos are picked up while the app polls.
  if (path === "/api/app/poll" && method === "GET") {
    try { await mediaJobsApi(request, env, url); } catch {}
    const last = await env.DB.prepare("SELECT created_at FROM offic8_messages WHERE conversation_id=? ORDER BY created_at DESC LIMIT 1").bind(conv).first();
    const nf = await env.DB.prepare("SELECT MAX(created_at) AS t FROM offic8_app_files WHERE device_id=?").bind(device.id).first();
    const newest = nf?.t ? Date.parse(nf.t) : 0;
    return json({ ok: true, lastMessageAt: last?.created_at || null, newestFileAt: newest ? new Date(newest).toISOString() : null });
  }
  if (path === "/api/app/health" && method === "GET") return json(await aiHealth(env));
  if (path === "/api/app/quick" && method === "GET") {
    const lines = {}; for (const [k, v] of Object.entries(QUICK_LINES)) lines[k] = v.map(l => quickFill(l, device.name));
    return json({ lines });
  }
  if (path === "/api/app/quick/warm" && method === "POST") { ctx.waitUntil(warmQuickVoices(env, appFace(), device.name)); return json({ ok: true }); }
  return json({ error: "Not found." }, 404);
}

export default {
  async scheduled(event, env, ctx) {
    await applyOwnerPhone(env).catch(() => {});
    if (event.cron === "* * * * *") {
      ctx.waitUntil(runDueCalls(env).catch(error => console.error("OFFIC8 scheduled calls failed", String(error?.message || error))));
      ctx.waitUntil((async () => { await loadAgents(env); await ensureOfficeVoices(env); await officeStoryTick(env); })().catch(error => console.error("Office voices failed", String(error?.message || error))));
      ctx.waitUntil((async () => { await loadAgents(env); await autoOllamaDeskChatTick(env); })().catch(error => console.error("Ollama-only Desk Chat failed", String(error?.message || error))));
      const scheduledAt = new Date(event?.scheduledTime || Date.now());
      if ((scheduledAt.getUTCHours() === 0 || scheduledAt.getUTCHours() === 12) && scheduledAt.getUTCMinutes() === 0) ctx.waitUntil(collectCommunityNews(env).catch(error => console.error("Community news collection failed", String(error?.message || error))));
      if (scheduledAt.getUTCMinutes() % 15 === 0) ctx.waitUntil(collectBreakingNews(env).catch(error => console.error("Breaking news check failed", String(error?.message || error))));
      return;
    }
    ctx.waitUntil(scheduledRun(event, env).catch(error => console.error("OFFIC8 scheduled run failed", String(error?.message || error))));
  },
  async fetch(request, env, ctx) {
    try {
    const url = new URL(request.url);
    if (url.pathname === "/api/office/activity" && request.method === "GET") return officeActivityApi(env);
    if (url.pathname.startsWith("/api/")) {
      await applyOwnerPhone(env).catch(() => {});
      await loadAgents(env); await loadCatalog(env); if (!url.hostname.endsWith(".internal")) { if (currentOrigin !== url.origin) { currentOrigin = url.origin; ctx?.waitUntil(putSetting(env, "public-origin", url.origin).catch(() => {})); } }
      // Backup for the every-minute cron: while the app is in use, place due scheduled calls (at most every 30 s).
      if (ctx && Date.now() - lastDueCheck > 30000) { lastDueCheck = Date.now(); ctx.waitUntil(runDueCalls(env).catch(() => {})); }
    }
    if (url.pathname.startsWith("/sites/")) return serveSite(env, url);
    if (url.pathname.startsWith("/api/app/")) return appApi(request, env, url, ctx);
    if (url.pathname === "/api/ai/health" && request.method === "GET") { const authError = await adminRequired(request, env); return authError || json(await aiHealth(env)); }
    if (url.pathname === "/api/content" || url.pathname.startsWith("/api/content/")) return contentApi(request, env, url);
    if (url.pathname === "/api/skills") return skillsApi(request, env, url);
    if (url.pathname === "/api/night-projects") return nightProjectsApi(request, env, url);
    if (url.pathname.startsWith("/api/reports/")) return reportsApi(request, env, url);
    if (url.pathname.startsWith("/api/learning/curriculum") || url.pathname.startsWith("/api/learning/lesson/")) return curriculumApi(request, env, url);
    const agentsMatch = url.pathname.match(/^\/api\/agents(?:\/([^/]+))?$/);
    if (agentsMatch) return agentsApi(request, env, url, agentsMatch[1] ? decodeURIComponent(agentsMatch[1]) : null);
    const convMatch = url.pathname.match(/^\/api\/conversations(?:\/([^/]+)(?:\/(messages))?)?$/);
    if (convMatch) return conversationsApi(request, env, url, convMatch[1] ? decodeURIComponent(convMatch[1]) : null, convMatch[2] || null);
    if (url.pathname === "/api/broadcast") return broadcastApi(request, env);
    if (url.pathname === "/api/office/community-news" && request.method === "GET") {
      try { return json(await getCommunityNews(env, { category: url.searchParams.get("category") || "", limit: url.searchParams.get("limit"), hours: url.searchParams.get("hours") })); }
      catch (error) { return json({ error: "Community news is temporarily unavailable.", detail: String(error?.message || error).slice(0, 180) }, 503); }
    }
    if (url.pathname === "/api/office/desk-chat" && request.method === "POST") return deskChatApi(request, env);
    if (url.pathname === "/api/office/ollama-desk-chat" && request.method === "POST") return deskChatApi(request, env, { localOnly: true });
    if ((url.pathname === "/api/office/scenes" || url.pathname === "/api/office/scene-voice") && request.method === "GET") return officeScenesApi(env, url);
    if (url.pathname === "/api/media-jobs") return mediaJobsApi(request, env, url);
    const kvMatch = url.pathname.match(/^\/api\/settings\/kv\/([a-z-]+)$/);
    if (kvMatch) return settingsKvApi(request, env, kvMatch[1]);
    if (url.pathname.startsWith("/api/learning")) return learningApi(request, env, url);
    if (url.pathname === "/api/agent-defaults") return agentDefaultsApi(request, env);
    if (url.pathname === "/api/audio") return audioStatusAll(env);
    const audioMatch = url.pathname.match(/^\/api\/audio\/([^/]+)\/([^/]+)$/);
    if (audioMatch) return audioApi(request, env, decodeURIComponent(audioMatch[1]), audioMatch[2]);
    if (url.pathname.startsWith("/api/telegram")) return telegramRoutes(request, env, url);
    if (url.pathname === "/api/phone/live-check" && request.method === "GET") return json(await liveCheck(env));
    if (url.pathname.startsWith("/api/phone/live/")) {
      if (!env.LIVE_CALL) return new Response("Live calls are not set up (LIVE_CALL binding missing).", { status: 501 });
      const lm = url.pathname.match(/^\/api\/phone\/live\/(owner|contact)\/([0-9a-f-]{36})\//);
      if (!lm) return new Response("Not found", { status: 404 });
      return env.LIVE_CALL.get(env.LIVE_CALL.idFromName(lm[1] + ":" + lm[2])).fetch(request);
    }
    if (url.pathname === "/api/phone" || url.pathname.startsWith("/api/phone/")) return phoneApi(request, env, url, ctx);
    if (url.pathname === "/api/transcribe" || url.pathname.startsWith("/api/speak/")) return voiceApi(request, env, url);
    if (url.pathname.startsWith("/api/quick/")) return quickApi(request, env, url);
    if (url.pathname === "/api/map") return officeMapApi(request, env);
    if (url.pathname === "/api/sprite-config") return spriteConfigApi(request, env);
    const spriteMatch = url.pathname.match(/^\/api\/sprite\/([^/]+)\/([^/]+)$/);
    if (spriteMatch) return spriteApi(request, env, decodeURIComponent(spriteMatch[1]), decodeURIComponent(spriteMatch[2]));
    if (url.pathname === "/api/settings/office-layout") return officeLayoutApi(request, env);
    if (url.pathname.startsWith("/api/admin/") || url.pathname.startsWith("/api/registry")) return adminApi(request, env, url);
    if (url.pathname === "/api/inbox" && request.method === "GET") return inboxApi(request, env, url);
    if (url.pathname === "/api/inbox" && request.method === "POST") return createTaskApi(request, env);
    if (url.pathname === "/api/inbox" && request.method === "DELETE") { // clear an agent's finished tasks (running ones stay)
      const e = await adminRequired(request, env); if (e) return e;
      await ensureTables(env);
      const ag = String(url.searchParams.get("agent") || "").trim().toLowerCase();
      if (!AGENTS.has(ag)) return json({ error: "Unknown agent." }, 400);
      const r = await env.DB.prepare("DELETE FROM offic8_tasks WHERE agent_id=? AND status NOT IN ('queued','in_progress','running')").bind(ag).run();
      return json({ ok: true, deleted: r.meta?.changes || 0 });
    }
    const workFilesMatch = url.pathname.match(/^\/api\/work-files\/([^/]+)(?:\/([^/]+))?$/);
    if (workFilesMatch) return workFilesApi(request, env, decodeURIComponent(workFilesMatch[1]), workFilesMatch[2] ? decodeURIComponent(workFilesMatch[2]) : null);
    const outputsMatch = url.pathname.match(/^\/api\/chat\/([^/]+)\/outputs$/);
    if (outputsMatch && request.method === "GET") return threadOutputsApi(request, env, decodeURIComponent(outputsMatch[1]));
    if (/^\/(api\/apk|download)\//.test(url.pathname)) { const r = await apkApi(request, env, url); if (r) return r; }
    if (/^\/api\/m\/(alarms|notes)(\/|$)/.test(url.pathname)) return alarmsApi(request, env, url);
    // GET /api/drive/files?folder=<link or id>: the folder's files and which pictures are new, reserved or used.
    if (url.pathname === "/api/drive/files" && request.method === "GET") { try { const l = await driveFiles(env, url.searchParams.get("folder") || ""); return json(l, l.ok ? 200 : 400); } catch (error) { return json({ ok: false, error: String(error?.message || error) }, 502); } }
    const attachMatch = url.pathname.match(/^\/api\/chat\/([^/]+)\/attach$/);
    if (attachMatch && request.method === "POST") return threadAttachApi(request, env, decodeURIComponent(attachMatch[1]));
    const historyMatch = url.pathname.match(/^\/api\/chat\/([^/]+)\/history$/);
    if (historyMatch) return chatHistoryApi(request, env, decodeURIComponent(historyMatch[1]));
    const chatMatch = url.pathname.match(/^\/api\/chat\/([^/]+)$/);
    if (chatMatch) return chat(request, env, decodeURIComponent(chatMatch[1]));
    if (url.pathname === "/api/ai/status") {
      const configured = Boolean(env.LITELLM_BASE_URL && (env.LITELLM_API_KEY || env.LITELLM_MASTER_KEY));
      if (!configured) return json({ configured: false, connected: false, provider: "LiteLLM", message: "Set the LiteLLM gateway URL and inference key." });
      try { await liteRequest(env, "/health/liveliness"); return json({ configured: true, connected: true, provider: "LiteLLM", message: "LiteLLM gateway is reachable." }); }
      catch (error) { return json({ configured: true, connected: false, provider: "LiteLLM", message: error.message }, 502); }
    }
    if (url.pathname === "/api/ai/models" && request.method === "GET") {
      const authError = await adminRequired(request, env);
      if (authError) return authError;
      try { const rows = await getModelRows(env); return json({ models: rows.map(x => ({ id: modelAlias(x), provider: modelProvider(x) })) }); }
      catch (error) { return json({ error: error.message }, 502); }
    }
    if (url.pathname === "/api/ai/keys-used" && request.method === "GET") return json({ aliases: await byokAliases(env), last: await getSetting(env, "byok-last", {}, true) || {} });
    if (url.pathname === "/api/health") return json({ ok: true, worker: "offic8", database: "offic8", bucket: "offic8", aiGateway: Boolean(env.LITELLM_BASE_URL && (env.LITELLM_API_KEY || env.LITELLM_MASTER_KEY)) });
    if (url.pathname === "/api/db") {
      const { results = [] } = await env.DB.prepare("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name").all();
      return json({ tables: results });
    }
    if (url.pathname === "/api/assets" && request.method === "GET") {
      const listed = await env.BUCKET.list({ limit: 100 });
      return json({ objects: listed.objects.map(o => ({ key: o.key, size: o.size, uploaded: o.uploaded })) });
    }
    return new Response(OFFIC8_INDEX_HTML, { headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-cache" } });
    } catch (error) {
      const message = String(error?.message || error || "Unknown Worker error").slice(0, 300);
      console.error("OFFIC8 request failed", { path: new URL(request.url).pathname, message });
      return json({ error: "Worker request failed: " + message }, 500);
    }
  }
};
