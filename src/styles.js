export const viewerStyles = `
:host{display:block;min-width:0;height:100%;font:14px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;color:#202a3c;color-scheme:light}
*{box-sizing:border-box}button,input,select{font:inherit}button{cursor:pointer}button:disabled{cursor:default;opacity:.4}
button:focus-visible,input:focus-visible,select:focus-visible{outline:2px solid #5268d8;outline-offset:2px}
.op-shell{position:relative;height:100%;min-height:0;display:flex;flex-direction:column;background:var(--office-preview-background,#eef0f4);overflow:hidden}



.op-navigation{display:flex;align-items:center;gap:10px;flex-wrap:wrap}

.op-viewport{flex:1;min-height:0;overflow:auto;position:relative;overscroll-behavior:contain}.op-content{min-height:100%;padding:12px;transform-origin:top left;zoom:var(--op-scale,1)}
.op-empty,.op-error{max-width:570px;margin:9vh auto;text-align:center;padding:32px;color:#728096}.op-empty strong,.op-error strong{display:block;font-size:18px;margin-bottom:8px;color:#34405a}.op-error{color:#9e3c3c}.op-error strong{color:#9e3c3c}
.op-paper{margin:auto;background:white;box-shadow:0 4px 24px #23345012;min-height:1000px;overflow-wrap:anywhere;line-height:1.65;color:#222}.op-paper p{margin:0 0 10px;min-height:1em;white-space:pre-wrap}.op-paper table{width:100%;border-collapse:collapse;margin:12px 0;table-layout:fixed}.op-paper td{border:1px solid #cdd3dd;padding:6px;vertical-align:top}.op-paper td p:last-child{margin-bottom:0}.op-paper img{max-width:100%;height:auto;vertical-align:middle}
.op-word-pages{display:flex;flex-wrap:wrap;align-items:flex-start;gap:24px;margin:0 auto}.op-word-page{flex:none;position:relative;box-sizing:border-box;overflow-wrap:break-word;color:#000;margin:0}.op-word-page-body{position:relative;display:flow-root}.op-word-page .op-word-paragraph{position:relative;margin:0;white-space:pre-wrap;overflow-wrap:break-word}.op-word-page .op-word-tab{display:inline-block;position:relative;height:0;vertical-align:baseline;text-indent:0}.op-word-leader-glyphs{position:absolute;left:0;width:100%;overflow:hidden;white-space:pre;text-indent:0}.op-word-page-number{display:inline-block;text-indent:0}.op-word-page table{font:inherit}.op-word-page td .op-word-paragraph{margin:0}
.op-word-page img{vertical-align:baseline}
.op-word-chart{max-width:100%;height:auto;vertical-align:baseline;font-family:"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;font-weight:400;font-style:normal;letter-spacing:normal}
.op-word-float .op-word-chart{max-width:none;display:block;height:100%}.op-slide-chart{position:absolute}
.op-tabs{display:flex;gap:4px;overflow:auto;background:#fff;border-bottom:1px solid #e0e4ec;padding:6px 12px;flex-shrink:0}.op-tabs button{border:0;background:transparent;color:#647089;padding:7px 14px;border-radius:5px;white-space:nowrap}.op-tabs button[aria-selected="true"]{background:#e8eeff;color:#3d56ba;font-weight:600}

.op-grid-wrap{background:white;width:max-content;min-width:100%}.op-grid{border-collapse:separate;border-spacing:0;table-layout:fixed;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif}.op-grid th,.op-grid td{border-right:1px solid #e0e5eb;border-bottom:1px solid #e0e5eb;padding:5px 9px;min-width:105px;height:31px;white-space:pre-wrap;overflow-wrap:anywhere;max-width:420px;vertical-align:top}.op-grid th{position:sticky;top:0;background:#f3f5f8;color:#718096;font-weight:400;text-align:center;z-index:2}.op-grid th:first-child{left:0;z-index:3;min-width:45px;width:45px}.op-grid tbody th{left:0;z-index:1}.op-grid td{cursor:cell}.op-grid td.op-selected{outline:2px solid #536ada;outline-offset:-2px;background:#edf1ff}

.op-sheet-window thead th[scope=col]{touch-action:pan-y pinch-zoom;user-select:none}
.op-sheet-window tbody th[scope=row]{touch-action:pan-x pinch-zoom;user-select:none}
.op-sheet-window.op-no-gridlines td{border-color:transparent}
.op-sheet-spacer.op-resizing{cursor:col-resize;user-select:none}.op-sheet-spacer.op-resizing .op-grid{pointer-events:none}
.op-sheet-spacer.op-resizing::after{content:"";position:absolute;z-index:4;inset:0 auto 0 var(--op-divider);width:2px;transform:translateX(-1px);background:#536ada;pointer-events:none}
.op-sheet-spacer.op-resizing-row{cursor:row-resize}
.op-sheet-spacer.op-resizing-row::after{inset:var(--op-divider) 0 auto;width:auto;height:2px;transform:translateY(-1px)}
.op-grid.op-sheet-formatted{border-collapse:collapse}.op-grid.op-sheet-formatted th,.op-grid.op-sheet-formatted td{min-width:0;max-width:none;padding:0;line-height:normal}.op-grid.op-sheet-formatted td{position:relative;overflow:hidden;height:auto}.op-grid.op-sheet-formatted tbody th{height:auto;font-size:12px}.op-cell-content{position:absolute;inset:2px 4px;display:flex;overflow:hidden}.op-cell-text{display:block;max-width:100%;overflow:hidden;text-overflow:clip;line-height:1.15}
.op-slide{position:relative;margin:0 auto;background:#fff;box-shadow:0 4px 24px #23345015;overflow:hidden}.op-slide-text,.op-slide-shape,.op-slide-image{position:absolute;white-space:pre-wrap;overflow-wrap:anywhere;overflow:hidden}.op-slide-text{line-height:1.2}.op-slide-image{object-fit:contain}

.op-pdf-page{display:block;margin:0 auto;background:white;box-shadow:0 4px 24px #23345018}
.op-slide-text{display:flex;flex-direction:column}.op-slide-text-content{width:100%;flex-shrink:0}.op-slide-paragraph{margin:0;min-height:1em;white-space:pre-wrap}.op-slide-image-frame{position:absolute;overflow:hidden}
.op-email{width:794px;margin:0 auto;background:#fff;border:1px solid #e0e5ee;border-radius:8px;padding:36px 40px;overflow-wrap:anywhere}.op-email-label{font-size:11px;color:#8693aa;letter-spacing:1px}.op-email-subject{font-size:24px;line-height:1.5;margin:10px 0 22px;font-weight:600}.op-email-headers{display:grid;grid-template-columns:70px 1fr;gap:9px 16px;margin:0;padding-bottom:24px;border-bottom:1px solid #edf0f5;font-size:12px}.op-email-headers dt{color:#8a96aa}.op-email-headers dd{margin:0;white-space:pre-wrap}.op-email-body{font:14px/1.9 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;white-space:pre-wrap;overflow-wrap:anywhere;margin:25px 0;min-height:160px}.op-email-attachments{border-top:1px solid #edf0f5;padding-top:20px}.op-email-attachments h2{font-size:12px;color:#7c8ba2;font-weight:500;margin:0 0 12px}.op-email-attachments ul{list-style:none;margin:0;padding:0;display:grid;gap:8px}.op-email-attachments li{padding:12px 16px;background:#f7f9fc;border:1px solid #e8edf4;border-radius:6px;display:flex;justify-content:space-between;gap:16px;font-size:12px}.op-email-attachments strong{font-weight:500}.op-email-attachments li>span{font-size:10px;color:#8a97ab}
@media(max-width:700px){.op-content{padding:14px}}

.op-auxiliary{flex-shrink:0}.op-auxiliary:empty{display:none}.op-viewport:focus-visible{outline:2px solid #697cd6;outline-offset:-2px}
.op-content{padding-bottom:calc(var(--op-zoom-safe-area,64px) / var(--op-scale,1))!important}
.op-zoom-controls{position:absolute;right:14px;bottom:14px;z-index:10;display:flex;align-items:center;gap:2px;padding:4px;background:rgba(255,255,255,.96);color:#45536b;border:1px solid #dfe4ec;border-radius:8px;box-shadow:0 3px 14px #23345018;user-select:none}.op-zoom-controls button{border:0;border-radius:5px;background:transparent;color:inherit;min-width:30px;height:28px;padding:0 7px;line-height:1}.op-zoom-controls button:hover{background:#eef1fa}
.op-zoom-controls .op-scale,.op-scale-input{width:44px;height:28px;padding:0 2px;text-align:center;font-size:12px;font-variant-numeric:tabular-nums}
.op-zoom-controls .op-scale{cursor:ew-resize;touch-action:none}.op-zoom-controls .op-scale:active{background:#e8eeff;color:#3d56ba}
.op-scale-input{border:1px solid #5268d8;border-radius:5px;color:inherit;user-select:text}.op-scale-input:focus-visible{outline-offset:-2px}
.op-slide-stack{display:flex;flex-direction:column;align-items:center;gap:18px;margin:0 auto}.op-slide-page{position:relative;flex:none}.op-pdf-stack{display:flex;flex-direction:column;align-items:center;gap:18px;margin:0 auto}.op-pdf-slot{position:relative;flex:none;background:#fff;box-shadow:0 4px 24px #23345018}
@media(max-width:700px){.op-content{padding:8px}.op-zoom-controls{right:8px;bottom:8px}}
`;
