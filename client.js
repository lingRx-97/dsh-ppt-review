/* global window, fetch */
/*
 * Client half of the PPT review assistant: a left-sidebar entry that opens a
 * global main-area page. All data comes from this plugin's own Host routes;
 * the page never sees model credentials.
 */
(function () {
  'use strict'

  var PACKAGE_ID = 'dsh-ppt-review'
  var NS = 'pptReview'
  var PANEL_ID = 'dsh-ppt-review-panel'
  var API_BASE = '/api/ppt-review-assistant'
  var CHECKED_IDS_KEY = 'pptReview.checkedIds.v1'
  var MAX_SELECTED_FILES = 20

  var zh = {
    'panel.label': 'PPT 复习助手',
    'page.title': 'PPT 复习助手',
    'page.subtitle': '把资料存在本机，让 DSH 助手帮你理提纲、出题、答疑。',
    'page.back': '返回对话',
    'library.title': '资料库',
    'library.count': '{count} 份',
    'library.local': '原文件只保存在本机：',
    'library.upload': '上传资料', 'library.uploading': '正在保存资料…', 'library.accept': '支持 .ppt / .pptx / .docx / .md / .markdown / .txt，原样保存，不覆盖同名文件',
    'library.refresh': '刷新列表',
    'library.emptyTitle': '还没有资料', 'library.emptyHint': '上传一份 PPT、PPTX、DOCX、Markdown 或 TXT 文件，它会出现在这里。', 'library.loading': '正在读取资料列表…',
    'library.retry': '重试',
    'file.pending': '已保存，点开即可抽取文字',
    'file.extracting': '正在抽取文字…',
    'file.meta': '{slides} 页 · 约 {chars} 字',
    'file.metaNoSlides': '约 {chars} 字',
    'file.noText': '未能抽取文字',
    'file.analyzed': '已生成复习笔记',
    'file.chatCount': '追问 {count} 次',
    'detail.selectTitle': '选一份资料开始复习', 'detail.selectHint': '从左边选一份资料；还没上传的话，先传一个 PPT、PPTX、DOCX、Markdown 或 TXT 文件。', 'detail.extracting': '正在抽取资料文字…', 'detail.extractFailed': '这份资料的文字没能抽取出来',
    'detail.generate': '生成复习提纲和自测题',
    'detail.regenerate': '重新生成',
    'detail.generating': 'DSH 助手正在阅读资料、整理提纲和出题…',
    'detail.generatingShort': '生成中…',
    'detail.generatedAt': '生成于 {time}',
    'detail.model': '模型：{model}',
    'detail.emptyTitle': '还没有复习笔记',
    'detail.emptyHint': '点上面的按钮，DSH 助手会基于这份资料生成复习提纲、自测题和参考答案。', 'detail.truncated': '资料较长，这次只把节选交给助手，提纲可能没有覆盖全部细节。',
    'detail.chatTitle': '继续追问',
    'detail.chatNeedAnalysis': '先点「生成复习提纲和自测题」，再就这份资料继续追问。',
    'chat.you': '我',
    'chat.assistant': '复习助手',
    'chat.placeholder': '就这份资料继续问，比如：这个公式怎么推导？',
    'chat.send': '发送',
    'chat.sending': 'DSH 助手正在思考…',
    'chat.empty': '生成提纲后可以继续追问，回答会结合资料内容和上面的笔记。',
    'chat.requireQuestion': '先输入你想问的问题。',
    'upload.invalidType': '只支持 .ppt、.pptx、.docx、.md、.markdown、.txt 文件。',
    'error.network': '网络请求失败，请确认 DSH 正在运行后再试。',
    'error.http': '请求失败（{status}）',
    'error.unknown': '出了点问题，请重试。',
    'action.retry': '重试',
    'action.cancel': '取消',
    'action.cancelled': '已取消，本次结果没有保存。',
    'action.reextract': '重新抽取文字',
    'upload.cancelled': '上传已取消，没有保存文件。',
    'confirm.unload': '还有任务在进行。刷新或关闭页面会取消它，本次结果不会保存。',
    'library.privacy': '原文件和笔记只存本机；生成或追问时，选中的资料文字和你的问题会发给 DSH 当前默认模型提供方。',
    'storeDir.label': '当前资料目录',
    'storeDir.change': '更改资料目录',
    'storeDir.editLabel': '新的资料目录（绝对路径）',
    'storeDir.placeholder': '输入本机绝对路径，例如 D:\\DSH-PPT-Review',
    'storeDir.note': '旧目录的文件不会自动删除、移动或复制，仍留在旧路径；新目录暂时看不到它们，切回旧目录后可恢复原文件、笔记和问答。',
    'storeDir.busy': '有任务正在进行，请等待完成后再更改资料目录。',
    'storeDir.save': '保存',
    'storeDir.saving': '正在切换…',
    'storeDir.pick': '选择目录…',
    'storeDir.requirePath': '请输入资料目录的绝对路径。',
    'storeDir.errorBadPath': '请输入资料目录的绝对路径（不支持相对路径或 ~）。',
    'storeDir.errorBusy': '请等当前任务结束后再切换资料目录。',
    'storeDir.errorNotDir': '目标路径不是文件夹，请选择其他目录。',
    'storeDir.errorUnwritable': '目标目录不可创建或不可写，请检查权限或换一个路径。',
    'storeDir.errorSave': '保存资料目录设置失败，已保留原目录。',
    'storeDir.errorPick': '无法打开系统目录选择器，请直接输入绝对路径。',
    'storeDir.switched': '资料目录已切换。旧目录的文件不会自动删除或移动；切回旧目录可恢复原文件、笔记和问答。',
    'file.analyzing': '正在生成复习笔记…',
    'file.asking': '正在回答追问…',
    'detail.busyHint': '离开这页也没关系，任务会在后台继续；回来后会自动更新。',
    'batch.selected': '已选 {count} 份',
    'batch.selectAll': '全选',
    'batch.clearAll': '清空',
    'batch.generate': '合并总结所选（{count} 份）',
    'batch.hint': '勾选多份资料，合成一份综合复习提纲；同一章拆成几份也能一起提交。', 'batch.title': '综合复习笔记（{count} 份资料）',
    'batch.includes': '包含：',
    'batch.truncated': '部分资料因当前模型上下文限制被节选；请先看文末「内容局限」。', 'batch.generating': 'DSH 正在把这 {count} 份资料合成一份复习笔记（最长等 8 分钟）…',
    'batch.cancelled': '已取消，这次综合总结没有保存。',
    'batch.tooMany': '一次最多勾选 {max} 份资料。',
    'batch.checkLabel': '勾选《{name}》',
  }

  var en = {
    'panel.label': 'PPT review assistant',
    'page.title': 'PPT review assistant',
    'page.subtitle': 'Keep study materials on this machine and let the DSH assistant build your outline, quizzes, and answers.',
    'page.back': 'Back to conversation',
    'library.title': 'Material library',
    'library.count': '{count} items',
    'library.local': 'Originals stay only on this machine: ',
    'library.upload': 'Upload materials', 'library.uploading': 'Saving material…', 'library.accept': 'Accepts .ppt / .pptx / .docx / .md / .markdown / .txt, kept unchanged, never overwrites a name',
    'library.refresh': 'Refresh list',
    'library.emptyTitle': 'No materials yet', 'library.emptyHint': 'Upload a PPT, PPTX, DOCX, Markdown, or TXT file and it will appear here.', 'library.loading': 'Reading the material list…',
    'library.retry': 'Retry',
    'file.pending': 'Saved; open it to extract text',
    'file.extracting': 'Extracting text…',
    'file.meta': '{slides} slides · about {chars} characters',
    'file.metaNoSlides': 'about {chars} characters',
    'file.noText': 'No extractable text',
    'file.analyzed': 'Review notes ready',
    'file.chatCount': '{count} follow-ups',
    'detail.selectTitle': 'Pick a material to start reviewing', 'detail.selectHint': 'Choose a material on the left; if there is none yet, upload a PPT, PPTX, DOCX, Markdown, or TXT file first.', 'detail.extracting': 'Extracting text from the material…', 'detail.extractFailed': 'Could not extract text from this material',
    'detail.generate': 'Generate outline and self-test',
    'detail.regenerate': 'Regenerate',
    'detail.generating': 'The DSH assistant is reading the material and drafting your notes…',
    'detail.generatingShort': 'Generating…',
    'detail.generatedAt': 'Generated {time}',
    'detail.model': 'Model: {model}',
    'detail.emptyTitle': 'No review notes yet',
    'detail.emptyHint': 'Use the button above to have the DSH assistant generate a review outline, self-test questions, and reference answers from this material.', 'detail.truncated': 'This material is long, so only an excerpt was sent to the assistant; the outline may not cover every detail.',
    'detail.chatTitle': 'Ask a follow-up',
    'detail.chatNeedAnalysis': 'Generate the outline and self-test first, then ask follow-up questions about this material.',
    'chat.you': 'Me',
    'chat.assistant': 'Review assistant',
    'chat.placeholder': 'Ask about this material, e.g. how is this formula derived?',
    'chat.send': 'Send',
    'chat.sending': 'The DSH assistant is thinking…',
    'chat.empty': 'After the notes are generated you can keep asking; answers use the material and the notes above.',
    'chat.requireQuestion': 'Type your question first.',
    'upload.invalidType': 'Only .ppt, .pptx, .docx, .md, .markdown, and .txt files are supported.',
    'error.network': 'Network request failed. Check that DSH is running, then try again.',
    'error.http': 'Request failed ({status})',
    'error.unknown': 'Something went wrong. Please try again.',
    'action.retry': 'Retry',
    'action.cancel': 'Cancel',
    'action.cancelled': 'Cancelled; this result was not saved.',
    'action.reextract': 'Retry text extraction',
    'upload.cancelled': 'Upload cancelled; no file was saved.',
    'confirm.unload': 'A task is still running. Refreshing or closing this page will cancel it and discard this result.',
    'library.privacy': 'Originals and notes stay on this machine. When generating or asking, the selected material text and your question are sent to the provider behind the DSH default model.',
    'storeDir.label': 'Current store folder',
    'storeDir.change': 'Change store folder',
    'storeDir.editLabel': 'New store folder (absolute path)',
    'storeDir.placeholder': 'Enter an absolute path, e.g. /Users/you/DSH-PPT-Review',
    'storeDir.note': 'Files in the old folder are not deleted, moved, or copied automatically; they stay in the old path. The new folder will not show them until you switch back, which restores the originals, notes, and Q&A.',
    'storeDir.busy': 'A task is in progress. Wait for it to finish before changing the store folder.',
    'storeDir.save': 'Save',
    'storeDir.saving': 'Switching…',
    'storeDir.pick': 'Choose folder…',
    'storeDir.requirePath': 'Enter an absolute path for the store folder.',
    'storeDir.errorBadPath': 'Enter an absolute path (relative paths and ~ are not supported).',
    'storeDir.errorBusy': 'Please wait for the current task to finish before switching the store folder.',
    'storeDir.errorNotDir': 'The target path is not a folder; choose another folder.',
    'storeDir.errorUnwritable': 'The target folder cannot be created or written; check permissions or choose another path.',
    'storeDir.errorSave': 'Failed to save the store folder setting; the previous folder is still active.',
    'storeDir.errorPick': 'Could not open the system folder picker; enter an absolute path instead.',
    'storeDir.switched': 'Store folder switched. Files in the old folder are not deleted or moved automatically; switch back to restore the originals, notes, and Q&A.',
    'file.analyzing': 'Generating review notes…',
    'file.asking': 'Answering a follow-up…',
    'detail.busyHint': 'You can leave this page; the task continues on the Host, and this page updates when you come back.',
    'batch.selected': '{count} selected',
    'batch.selectAll': 'Select all',
    'batch.clearAll': 'Clear',
    'batch.generate': 'Summarize selected ({count})',
    'batch.hint': 'Tick several materials to get one combined review outline; parts of the same chapter can be submitted together.', 'batch.title': 'Combined review notes ({count} materials)',
    'batch.includes': 'Includes: ',
    'batch.truncated': 'Some material text was excerpted to fit the current model context; see “Content limits” at the end.', 'batch.generating': 'DSH is combining {count} materials into one review note (up to 8 minutes)…',
    'batch.cancelled': 'Cancelled; this combined summary was not saved.',
    'batch.tooMany': 'You can select at most {max} materials at once.',
    'batch.checkLabel': 'Select {name}',
  }

  var CSS = [
    '.dshr-page { height:100%; overflow-y:auto; box-sizing:border-box; color:var(--dsw-alias-label-primary); background:var(--dsw-alias-bg-base); }',
    '.dshr-page *, .dshr-page *::before, .dshr-page *::after { box-sizing:border-box; }',
    '.dshr-stack { max-width:1120px; margin:0 auto; padding:24px clamp(16px,3.6vw,40px) 56px; display:flex; flex-direction:column; gap:18px; }',
    '.dshr-header { display:flex; align-items:flex-start; gap:14px; flex-wrap:wrap; }',
    '.dshr-back { display:inline-flex; align-items:center; gap:6px; height:32px; padding:0 11px; border-radius:9px; border:1px solid var(--dsw-alias-border-l1); background:var(--dsw-alias-bg-layer-1); color:var(--dsw-alias-label-secondary); font:inherit; font-size:13px; cursor:pointer; flex:none; }',
    '.dshr-back:hover { color:var(--dsw-alias-label-primary); border-color:var(--dsw-alias-border-l2); }',
    '.dshr-heading { min-width:200px; flex:1 1 260px; }',
    '.dshr-title { margin:0; font-size:22px; line-height:1.3; font-weight:650; letter-spacing:0; }',
    '.dshr-subtitle { margin:6px 0 0; color:var(--dsw-alias-label-secondary); font-size:13px; line-height:1.6; }',
    '.dshr-layout { display:grid; grid-template-columns:minmax(250px,320px) minmax(0,1fr); gap:18px; align-items:start; }',
    '.dshr-card { background:var(--dsw-alias-bg-layer-1); border:1px solid var(--dsw-alias-border-l1); border-radius:16px; }',
    '.dshr-library { min-width:0; position:sticky; top:16px; max-height:calc(100vh - 32px); display:flex; }',
    '.dshr-libraryCard { flex:1 1 auto; min-height:0; max-height:100%; display:flex; flex-direction:column; overflow:hidden; }',
    '.dshr-libHead { padding:16px 14px 8px; display:flex; flex-direction:column; gap:10px; flex:none; }',
    '.dshr-libTitleRow { display:flex; align-items:baseline; justify-content:space-between; gap:8px; }',
    '.dshr-sectionTitle { margin:0; font-size:15px; font-weight:650; }',
    '.dshr-count { font-size:12px; color:var(--dsw-alias-label-tertiary); white-space:nowrap; }',
    '.dshr-libActions { display:flex; align-items:center; gap:8px; }',
    '.dshr-libActions .dshr-btnPrimary { flex:1 1 auto; }',
    '.dshr-hint { margin:0; padding:0 14px 10px; font-size:11.5px; line-height:1.55; color:var(--dsw-alias-label-tertiary); }',
    '.dshr-btn { display:inline-flex; align-items:center; justify-content:center; gap:6px; min-height:34px; padding:0 12px; border-radius:9px; border:1px solid var(--dsw-alias-border-l2); background:var(--dsw-alias-bg-layer-1); color:var(--dsw-alias-label-primary); font:inherit; font-size:13px; font-weight:550; line-height:1.2; cursor:pointer; white-space:nowrap; }',
    '.dshr-btn:hover:not(:disabled) { background:var(--dsw-alias-bg-layer-2); }',
    '.dshr-btn:disabled { opacity:.55; cursor:default; }',
    '.dshr-btnPrimary { color:var(--dsw-alias-brand-primary); border-color:var(--dsw-alias-brand-primary); }',
    '.dshr-iconBtn { width:36px; min-height:36px; height:36px; padding:0; flex:none; color:var(--dsw-alias-label-secondary); }',
    '.dshr-page button:focus-visible, .dshr-page textarea:focus-visible, .dshr-page input:focus-visible { outline:2px solid var(--dsw-alias-brand-primary); outline-offset:2px; }',
    '.dshr-progressWrap { display:flex; flex-direction:column; gap:7px; padding:0 14px 12px; font-size:12px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-progressBar { position:relative; overflow:hidden; height:4px; border-radius:999px; background:var(--dsw-alias-bg-layer-2); }',
    '.dshr-progressFill { position:absolute; top:0; bottom:0; width:36%; border-radius:inherit; background:var(--dsw-alias-brand-primary); animation:dshr-slide 1.25s ease-in-out infinite; }',
    '@keyframes dshr-slide { 0% { left:-38%; } 100% { left:102%; } }',
    '.dshr-error { display:flex; align-items:center; gap:8px; flex-wrap:wrap; margin:12px 0 0; padding:10px 12px; border:1px solid var(--dsw-alias-state-error-primary); border-radius:10px; color:var(--dsw-alias-state-error-primary); background:var(--dsw-alias-bg-base); font-size:13px; line-height:1.55; overflow-wrap:anywhere; }',
    '.dshr-libraryCard .dshr-error { margin:0 10px 10px; }',
    '.dshr-linkBtn { border:0; background:transparent; color:var(--dsw-alias-brand-primary); font:inherit; font-size:13px; text-decoration:underline; cursor:pointer; padding:0; }',
    '.dshr-fileList { list-style:none; margin:0; padding:8px; overflow-y:auto; flex:1 1 auto; min-height:0; display:flex; flex-direction:column; gap:4px; }',
    '.dshr-fileRow { width:100%; text-align:left; display:flex; flex-direction:column; gap:5px; padding:10px 12px; border-radius:10px; border:1px solid transparent; background:transparent; color:var(--dsw-alias-label-primary); font:inherit; cursor:pointer; }',
    '.dshr-fileRow:hover:not(:disabled) { background:var(--dsw-alias-bg-layer-2); }',
    '.dshr-fileRowActive { background:var(--dsw-alias-bg-layer-2); border-color:var(--dsw-alias-brand-primary); }',
    '.dshr-fileRow:disabled { cursor:default; opacity:.65; }',
    '.dshr-fileName { font-size:13.5px; line-height:1.45; font-weight:600; overflow-wrap:anywhere; }',
    '.dshr-fileMeta { font-size:12px; color:var(--dsw-alias-label-tertiary); line-height:1.5; overflow-wrap:anywhere; }',
    '.dshr-libFoot { padding:10px 14px 12px; border-top:1px solid var(--dsw-alias-border-l1); display:flex; flex-direction:column; gap:4px; flex:none; }',
    '.dshr-localLabel { font-size:11.5px; color:var(--dsw-alias-label-tertiary); line-height:1.4; }',
    '.dshr-path { font-size:11.5px; color:var(--dsw-alias-label-secondary); overflow-wrap:anywhere; word-break:break-all; font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace; }',
    '.dshr-privacy { font-size:11.5px; line-height:1.55; color:var(--dsw-alias-label-tertiary); overflow-wrap:anywhere; }',
    '.dshr-storeHead { display:flex; align-items:center; justify-content:space-between; gap:8px; } .dshr-linkBtn:disabled { opacity:.55; cursor:default; }',
    '.dshr-storeBusy { font-size:11.5px; line-height:1.5; color:var(--dsw-alias-state-warn-primary); overflow-wrap:anywhere; }',
    '.dshr-storeNotice { font-size:11.5px; line-height:1.5; color:var(--dsw-alias-label-secondary); overflow-wrap:anywhere; }',
    '.dshr-storeEditor { display:flex; flex-direction:column; gap:8px; padding-top:6px; border-top:1px dashed var(--dsw-alias-border-l1); margin-top:2px; }',
    '.dshr-input { width:100%; min-height:34px; padding:6px 10px; border-radius:9px; border:1px solid var(--dsw-alias-border-l2); background:var(--dsw-alias-bg-base); color:var(--dsw-alias-label-primary); font:inherit; font-size:12.5px; line-height:1.4; }',
    '.dshr-storeActions { display:flex; gap:8px; flex-wrap:wrap; } .dshr-storeActions .dshr-btn { min-height:30px; padding:0 10px; font-size:12px; }',
    '.dshr-storeNote { margin:0; font-size:11px; line-height:1.55; color:var(--dsw-alias-label-tertiary); overflow-wrap:anywhere; }',
    '.dshr-generatingRow { display:flex; align-items:center; gap:10px; flex-wrap:wrap; }',
    '.dshr-extractActions { margin-top:10px; display:flex; gap:8px; flex-wrap:wrap; }',
    '.dshr-fileItem { display:flex; align-items:flex-start; gap:2px; }',
    '.dshr-fileItem .dshr-fileRow { flex:1 1 auto; width:auto; min-width:0; }',
    '.dshr-check { flex:none; width:16px; height:16px; margin:12px 4px 0 6px; accent-color:var(--dsw-alias-brand-primary); cursor:pointer; }',
    '.dshr-check:disabled { cursor:default; }',
    '.dshr-batchBox { margin:0 10px 8px; padding:10px 11px 11px; border:1px solid var(--dsw-alias-border-l1); border-radius:12px; display:flex; flex-direction:column; gap:8px; background:var(--dsw-alias-bg-base); }',
    '.dshr-batchBoxActive { border-color:var(--dsw-alias-brand-primary); }',
    '.dshr-batchRow { display:flex; align-items:center; justify-content:space-between; gap:8px; font-size:12.5px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-batchBtn { width:100%; }',
    '.dshr-batchHint { margin:0; font-size:11.5px; line-height:1.55; color:var(--dsw-alias-label-tertiary); }',
    '.dshr-batchCard { padding:22px clamp(16px,2.4vw,28px) 26px; }',
    '.dshr-batchMeta { margin-top:6px; font-size:12.5px; color:var(--dsw-alias-label-tertiary); line-height:1.5; overflow-wrap:anywhere; }',
    '.dshr-batchSources { margin-top:10px; padding:9px 12px; border-radius:9px; background:var(--dsw-alias-bg-layer-2); font-size:12.5px; line-height:1.6; color:var(--dsw-alias-label-secondary); overflow-wrap:anywhere; }',
    '.dshr-batchCard .dshr-generating { margin-top:14px; }',
    '.dshr-empty { display:flex; flex-direction:column; align-items:center; text-align:center; gap:8px; padding:34px 16px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-emptySmall { padding:26px 12px; }',
    '.dshr-emptyIcon { color:var(--dsw-alias-label-tertiary); margin-bottom:2px; }',
    '.dshr-emptyTitle { font-size:14.5px; font-weight:600; color:var(--dsw-alias-label-primary); }',
    '.dshr-emptyHint { font-size:12.5px; line-height:1.65; max-width:420px; color:var(--dsw-alias-label-tertiary); overflow-wrap:anywhere; }',
    '.dshr-placeholder { padding:26px 14px; text-align:center; font-size:12.5px; color:var(--dsw-alias-label-tertiary); }',
    '.dshr-detail { min-width:0; display:flex; flex-direction:column; gap:14px; }',
    '.dshr-detailCard { padding:22px clamp(16px,2.4vw,28px) 26px; min-height:340px; }',
    '.dshr-detailHead { display:flex; align-items:flex-start; justify-content:space-between; gap:14px; flex-wrap:wrap; margin-bottom:6px; }',
    '.dshr-detailTitleWrap { min-width:0; flex:1 1 240px; }',
    '.dshr-detailName { margin:0; font-size:17px; line-height:1.45; font-weight:650; overflow-wrap:anywhere; }',
    '.dshr-detailMeta { margin-top:6px; font-size:12.5px; color:var(--dsw-alias-label-tertiary); line-height:1.5; overflow-wrap:anywhere; }',
    '.dshr-generating { display:flex; flex-direction:column; gap:7px; margin:14px 0 4px; font-size:12.5px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-generating .dshr-progressWrap { padding:0; }',
    '.dshr-note { margin:12px 0 0; padding:9px 12px; border-radius:9px; background:var(--dsw-alias-bg-layer-2); color:var(--dsw-alias-label-secondary); font-size:12.5px; line-height:1.6; overflow-wrap:anywhere; }',
    '.dshr-noteWarn { color:var(--dsw-alias-state-warn-primary); }',
    '.dshr-loadingBlock { display:flex; flex-direction:column; gap:10px; padding:26px 0 8px; font-size:13px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-loadingBlock .dshr-progressWrap { padding:0; }',
    '.dshr-extractFail { margin-top:14px; padding:14px 16px; border:1px solid var(--dsw-alias-state-warn-primary); border-radius:12px; background:var(--dsw-alias-bg-base); }',
    '.dshr-warnTitle { font-size:14px; font-weight:650; color:var(--dsw-alias-state-warn-primary); margin-bottom:6px; }',
    '.dshr-warnBody { font-size:13px; line-height:1.65; color:var(--dsw-alias-label-secondary); overflow-wrap:anywhere; }',
    '.dshr-markdown { font-size:14px; line-height:1.75; color:var(--dsw-alias-label-primary); overflow-wrap:anywhere; }',
    '.dshr-markdown > :first-child { margin-top:0; }',
    '.dshr-markdown > :last-child { margin-bottom:0; }',
    '.dshr-md-h1 { font-size:19px; font-weight:650; line-height:1.4; margin:24px 0 10px; }',
    '.dshr-md-h2 { font-size:17px; font-weight:650; line-height:1.4; margin:22px 0 10px; }',
    '.dshr-md-h3 { font-size:15px; font-weight:650; line-height:1.45; margin:18px 0 8px; }',
    '.dshr-md-h4, .dshr-md-h5, .dshr-md-h6 { font-size:14px; font-weight:650; line-height:1.5; margin:14px 0 6px; }',
    '.dshr-md-p { margin:8px 0; white-space:pre-wrap; }',
    '.dshr-markdown ul, .dshr-markdown ol { margin:8px 0; padding-left:22px; display:flex; flex-direction:column; gap:5px; }',
    '.dshr-markdown li { line-height:1.7; padding-left:2px; }',
    '.dshr-markdown li::marker { color:var(--dsw-alias-label-tertiary); }',
    '.dshr-markdown strong { font-weight:650; color:var(--dsw-alias-label-primary); }',
    '.dshr-markdown code { font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace; font-size:.9em; padding:1px 5px; border-radius:5px; background:var(--dsw-alias-bg-layer-2); }',
    '.dshr-md-pre { margin:10px 0; padding:12px; border-radius:10px; background:var(--dsw-alias-bg-layer-2); overflow-x:auto; font-size:12.5px; line-height:1.6; }',
    '.dshr-md-pre code { padding:0; background:transparent; }',
    '.dshr-md-hr { border:0; border-top:1px solid var(--dsw-alias-border-l1); margin:16px 0; }',
    '.dshr-md-quote { margin:8px 0; padding:2px 0 2px 12px; border-left:3px solid var(--dsw-alias-border-l2); color:var(--dsw-alias-label-secondary); white-space:pre-wrap; }',
    '.dshr-chat { margin-top:24px; padding-top:20px; border-top:1px solid var(--dsw-alias-border-l1); display:flex; flex-direction:column; gap:12px; }',
    '.dshr-chatTitle { margin:0; font-size:15px; font-weight:650; }',
    '.dshr-chatList { display:flex; flex-direction:column; gap:12px; }',
    '.dshr-msg { display:flex; flex-direction:column; gap:4px; max-width:100%; }',
    '.dshr-msgUser { align-self:flex-end; align-items:flex-end; max-width:86%; }',
    '.dshr-msgWho { font-size:11.5px; color:var(--dsw-alias-label-tertiary); }',
    '.dshr-msgBody { padding:10px 12px; border-radius:12px; border:1px solid var(--dsw-alias-border-l1); background:var(--dsw-alias-bg-layer-2); max-width:100%; overflow-wrap:anywhere; font-size:13.5px; line-height:1.65; }',
    '.dshr-msgBodyUser { border-color:var(--dsw-alias-border-l2); white-space:pre-wrap; color:var(--dsw-alias-label-primary); }',
    '.dshr-msgAssistant .dshr-msgBody { background:var(--dsw-alias-bg-base); }',
    '.dshr-msg .dshr-markdown { font-size:13.5px; }',
    '.dshr-chatEmpty, .dshr-chatLocked { font-size:12.5px; color:var(--dsw-alias-label-tertiary); line-height:1.6; }',
    '.dshr-chatLocked { padding:10px 12px; border-radius:10px; background:var(--dsw-alias-bg-layer-2); }',
    '.dshr-chatPending { display:flex; align-items:center; gap:10px; font-size:12.5px; color:var(--dsw-alias-label-secondary); }',
    '.dshr-chatPending .dshr-progressBar { flex:1 1 160px; }',
    '.dshr-chatError { margin:0; }',
    '.dshr-composer { display:flex; align-items:flex-end; gap:8px; }',
    '.dshr-textarea { flex:1 1 auto; min-width:0; min-height:68px; max-height:200px; resize:vertical; padding:10px 12px; border-radius:10px; border:1px solid var(--dsw-alias-border-l2); background:var(--dsw-alias-bg-base); color:var(--dsw-alias-label-primary); font:inherit; font-size:13.5px; line-height:1.55; }',
    '.dshr-textarea::placeholder { color:var(--dsw-alias-label-tertiary); }',
    '.dshr-composer .dshr-btn { min-height:38px; padding:0 14px; flex:none; }',
    '@media (max-width:860px) { .dshr-layout { grid-template-columns:minmax(0,1fr); } .dshr-library { position:static; max-height:none; } .dshr-libraryCard { max-height:420px; } }',
    '@media (max-width:560px) { .dshr-stack { padding-top:18px; gap:14px; } .dshr-title { font-size:20px; } .dshr-detailHead .dshr-btnPrimary { width:100%; } .dshr-msgUser { max-width:94%; } }',
    '@media (prefers-reduced-motion: reduce) { .dshr-progressFill { animation:none; left:0; width:100%; opacity:.65; } }',
  ].join('\n')

  window.__ModuleLoader__.load({
    id: PACKAGE_ID,
    factory: function (require) {
      var React = require('react')
      var h = React.createElement
      var useState = React.useState
      var useEffect = React.useEffect
      var useRef = React.useRef
      var useCallback = React.useCallback

      function iconProps(size) {
        return {
          'aria-hidden': true,
          width: size || 14,
          height: size || 14,
          viewBox: '0 0 24 24',
          fill: 'none',
          stroke: 'currentColor',
          strokeWidth: 1.8,
          strokeLinecap: 'round',
          strokeLinejoin: 'round',
          style: { display: 'block', flex: 'none' },
        }
      }

      function IconBack(props) {
        return h('svg', iconProps(props.size), h('path', { d: 'M15 5l-7 7 7 7' }))
      }
      function IconUpload(props) {
        return h('svg', iconProps(props.size),
          h('path', { d: 'M12 16V4' }),
          h('path', { d: 'M7.5 8.5L12 4l4.5 4.5' }),
          h('path', { d: 'M5 15v4a1 1 0 001 1h12a1 1 0 001-1v-4' }))
      }
      function IconRefresh(props) {
        return h('svg', iconProps(props.size),
          h('path', { d: 'M20 11a8 8 0 10-2.3 6.4' }),
          h('path', { d: 'M20 4v7h-7' }))
      }
      function IconDoc(props) {
        return h('svg', iconProps(props.size),
          h('path', { d: 'M7 3.5h7l3.5 3.5V20a.5.5 0 01-.5.5H7a.5.5 0 01-.5-.5V4a.5.5 0 01.5-.5z' }),
          h('path', { d: 'M14 3.5V7h3.5' }),
          h('path', { d: 'M9 12h6M9 15.5h6' }))
      }
      function IconSend(props) {
        return h('svg', iconProps(props.size),
          h('path', { d: 'M20 4L10.5 13.5' }),
          h('path', { d: 'M20 4l-6 16-3.5-6.5L4 10z' }))
      }
      function IconSpark(props) {
        return h('svg', Object.assign(iconProps(props.size), { fill: 'currentColor', stroke: 'none' }),
          h('path', { d: 'M12 2.8l1.9 5.5 5.5 1.9-5.5 1.9L12 17.6l-1.9-5.5L4.6 10.2l5.5-1.9z' }),
          h('path', { d: 'M18.6 16.2l.7 2 2 .7-2 .7-.7 2-.7-2-2-.7 2-.7z' }))
      }

      /** Sidebar entry glyph; the sidebar owns the button and label. */
      function ReviewPanelIcon(props) {
        var size = typeof props.size === 'number' && props.size > 0 ? props.size : 18
        return h('svg', {
          'aria-hidden': true,
          width: size,
          height: size,
          viewBox: '0 0 24 24',
          fill: 'none',
          stroke: 'currentColor',
          strokeWidth: 1.7,
          strokeLinecap: 'round',
          strokeLinejoin: 'round',
          style: { display: 'block' },
        },
        h('rect', { x: 3, y: 4, width: 18, height: 12.5, rx: 2.4 }),
        h('path', { d: 'M8.2 10.2l2.1 2.1 3.8-4.2', strokeWidth: 2 }),
        h('path', { d: 'M12 16.5v3.2M8.5 20h7' }))
      }

      function ProgressBar(props) {
        return h('div', { className: 'dshr-progressBar', role: 'progressbar', 'aria-label': props.label },
          h('span', { className: 'dshr-progressFill' }))
      }

      function renderInline(text, keyPrefix) {
        var nodes = []
        var pattern = /(\*\*[^*]+\*\*|`[^`]+`)/g
        var last = 0
        var match
        var index = 0
        while ((match = pattern.exec(text)) !== null) {
          if (match.index > last) nodes.push(text.slice(last, match.index))
          var token = match[0]
          if (token.slice(0, 2) === '**') {
            nodes.push(h('strong', { key: keyPrefix + '-b' + index }, token.slice(2, -2)))
          } else {
            nodes.push(h('code', { key: keyPrefix + '-c' + index }, token.slice(1, -1)))
          }
          index++
          last = pattern.lastIndex
        }
        if (last < text.length) nodes.push(text.slice(last))
        return nodes
      }

      function isHeadingLine(line) { return /^(#{1,6})\s+/.test(line.trim()) }
      function isUlLine(line) { return /^\s*[-*+]\s+/.test(line) }
      function isOlLine(line) { return /^\s*\d+[.)]\s+/.test(line) }
      function isHrLine(line) { return /^\s*([-*_])\1{2,}\s*$/.test(line) }
      function isFenceLine(line) { return /^```/.test(line.trim()) }

      /** Small safe Markdown renderer: headings, lists, quotes, code fences, bold and inline code. */
      function MarkdownView(props) {
        var lines = String(props.text || '').replace(/\r\n?/g, '\n').split('\n')
        var blocks = []
        var i = 0
        var k = 0
        while (i < lines.length) {
          var raw = lines[i]
          var line = raw.trim()
          if (line === '') { i++; continue }
          if (isFenceLine(raw)) {
            i++
            var code = []
            while (i < lines.length && !isFenceLine(lines[i])) { code.push(lines[i]); i++ }
            if (i < lines.length) i++
            blocks.push(h('pre', { key: 'b' + k++, className: 'dshr-md-pre' }, h('code', null, code.join('\n'))))
            continue
          }
          var heading = /^(#{1,6})\s+(.*)$/.exec(line)
          if (heading !== null) {
            var level = Math.min(6, heading[1].length)
            blocks.push(h('h' + level, { key: 'b' + k++, className: 'dshr-md-h dshr-md-h' + level },
              renderInline(heading[2], 'h' + k)))
            i++
            continue
          }
          if (isHrLine(raw)) { blocks.push(h('hr', { key: 'b' + k++, className: 'dshr-md-hr' })); i++; continue }
          if (isUlLine(raw)) {
            var ul = []
            while (i < lines.length && isUlLine(lines[i])) {
              ul.push(lines[i].replace(/^\s*[-*+]\s+/, ''))
              i++
            }
            var ulKey = k++
            blocks.push(h('ul', { key: 'b' + ulKey }, ul.map(function (item, j) {
              return h('li', { key: 'li' + j }, renderInline(item, 'u' + ulKey + '-' + j))
            })))
            continue
          }
          if (isOlLine(raw)) {
            var ol = []
            var start = Number(/^\s*(\d+)/.exec(raw)[1])
            while (i < lines.length && isOlLine(lines[i])) {
              ol.push(lines[i].replace(/^\s*\d+[.)]\s+/, ''))
              i++
            }
            var olKey = k++
            blocks.push(h('ol', { key: 'b' + olKey, start: start !== 1 ? start : undefined }, ol.map(function (item, j) {
              return h('li', { key: 'li' + j }, renderInline(item, 'o' + olKey + '-' + j))
            })))
            continue
          }
          if (/^\s*>/.test(raw)) {
            var quote = []
            while (i < lines.length && /^\s*>/.test(lines[i])) {
              quote.push(lines[i].replace(/^\s*>\s?/, ''))
              i++
            }
            var qKey = k++
            blocks.push(h('p', { key: 'b' + qKey, className: 'dshr-md-quote' }, renderInline(quote.join('\n'), 'q' + qKey)))
            continue
          }
          var para = []
          while (i < lines.length && lines[i].trim() !== '' && !isFenceLine(lines[i]) && !isHeadingLine(lines[i])
            && !isUlLine(lines[i]) && !isOlLine(lines[i]) && !isHrLine(lines[i]) && !/^\s*>/.test(lines[i])) {
            para.push(lines[i])
            i++
          }
          if (para.length === 0) { i++; continue }
          var pKey = k++
          blocks.push(h('p', { key: 'b' + pKey, className: 'dshr-md-p' }, renderInline(para.join('\n'), 'p' + pKey)))
        }
        return h('div', { className: 'dshr-markdown' }, blocks)
      }

      function errorMessage(error, t) {
        if (error && error.code === 'NETWORK') return t('error.network')
        if (error && error.code === 'HTTP') return t('error.http', { status: error.status })
        if (error && typeof error.message === 'string' && error.message !== '') return error.message
        return t('error.unknown')
      }

      function request(path, init) {
        return fetch(API_BASE + path, Object.assign({ credentials: 'same-origin', cache: 'no-store' }, init)).then(function (res) {
          return res.json().catch(function () { return null }).then(function (data) {
            if (!res.ok) {
              var message = data && data.error && typeof data.error.message === 'string' && data.error.message !== ''
                ? data.error.message
                : null
              var error = new Error(message || ('HTTP ' + res.status))
              error.code = message ? (data.error.code || 'REQUEST_FAILED') : 'HTTP'
              error.status = res.status
              throw error
            }
            return data
          })
        }, function (error) {
          if (error && error.name === 'AbortError') throw error
          var network = new Error('NETWORK')
          network.code = 'NETWORK'
          throw network
        })
      }

      function formatTime(iso) {
        if (!iso) return ''
        var date = new Date(iso)
        if (Number.isNaN(date.getTime())) return ''
        try {
          return date.toLocaleString(undefined, { month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' })
        } catch (error) {
          return date.toLocaleString()
        }
      }

      function fileMetaText(file, t) {
        var parts = []
        var ex = file.extraction
        if (ex && ex.ok) {
          parts.push(ex.slideCount ? t('file.meta', { slides: ex.slideCount, chars: ex.charCount }) : t('file.metaNoSlides', { chars: ex.charCount }))
        } else if (ex && ex.ok === false) {
          parts.push(t('file.noText'))
        } else {
          parts.push(t('file.pending'))
        }
        if (file.hasAnalysis) parts.push(t('file.analyzed'))
        if (file.chatCount > 0) parts.push(t('file.chatCount', { count: Math.floor(file.chatCount / 2) }))
        if (file.busy === 'analyze') parts.push(t('file.analyzing'))
        else if (file.busy === 'ask') parts.push(t('file.asking'))
        return parts.join(' · ')
      }

      function ReviewPage(props) {
        var t = props.t
        var close = props.close
        var pickDirectory = props.pickDirectory
        var filesState = useState([])
        var files = filesState[0]
        var setFiles = filesState[1]
        var storeDirState = useState('')
        var storeDir = storeDirState[0]
        var setStoreDir = storeDirState[1]
        var listLoadingState = useState(true)
        var listLoading = listLoadingState[0]
        var setListLoading = listLoadingState[1]
        var listErrorState = useState('')
        var listError = listErrorState[0]
        var setListError = listErrorState[1]
        var selectedState = useState(null)
        var selectedId = selectedState[0]
        var setSelectedId = selectedState[1]
        var detailState = useState(null)
        var detail = detailState[0]
        var setDetail = detailState[1]
        var detailLoadingState = useState(false)
        var detailLoading = detailLoadingState[0]
        var setDetailLoading = detailLoadingState[1]
        var detailErrorState = useState('')
        var detailError = detailErrorState[0]
        var setDetailError = detailErrorState[1]
        var detailNonceState = useState(0)
        var detailNonce = detailNonceState[0]
        var setDetailNonce = detailNonceState[1]
        var uploadingState = useState(false)
        var uploading = uploadingState[0]
        var setUploading = uploadingState[1]
        var serverUploadingState = useState(false)
        var serverUploading = serverUploadingState[0]
        var setServerUploading = serverUploadingState[1]
        var uploadErrorState = useState('')
        var uploadError = uploadErrorState[0]
        var setUploadError = uploadErrorState[1]
        var generatingState = useState(false)
        var generating = generatingState[0]
        var setGenerating = generatingState[1]
        var actionErrorState = useState('')
        var actionError = actionErrorState[0]
        var setActionError = actionErrorState[1]
        var askErrorState = useState('')
        var askError = askErrorState[0]
        var setAskError = askErrorState[1]
        var questionState = useState('')
        var question = questionState[0]
        var setQuestion = questionState[1]
        var askingState = useState(false)
        var asking = askingState[0]
        var setAsking = askingState[1]
        var checkedIdsState = useState(function () {
          try {
            var raw = window.localStorage.getItem(CHECKED_IDS_KEY)
            var parsed = raw ? JSON.parse(raw) : []
            if (Array.isArray(parsed)) {
              var valid = parsed.filter(function (item) { return typeof item === 'string' && /^[a-f0-9]{24}$/.test(item) })
              var unique = []
              for (var ci = 0; ci < valid.length && unique.length < MAX_SELECTED_FILES; ci++) {
                if (unique.indexOf(valid[ci]) < 0) unique.push(valid[ci])
              }
              return unique
            }
          } catch (error) {}
          return []
        })
        var checkedIds = checkedIdsState[0]
        var setCheckedIds = checkedIdsState[1]
        var batchState = useState(null)
        var batch = batchState[0]
        var setBatch = batchState[1]
        var batchRunningState = useState(false)
        var batchRunning = batchRunningState[0]
        var setBatchRunning = batchRunningState[1]
        var batchErrorState = useState('')
        var batchError = batchErrorState[0]
        var setBatchError = batchErrorState[1]
        var batchNonceState = useState(0)
        var batchNonce = batchNonceState[0]
        var setBatchNonce = batchNonceState[1]
        var storeDirEditingState = useState(false); var storeDirEditing = storeDirEditingState[0]; var setStoreDirEditing = storeDirEditingState[1]
        var storeDirDraftState = useState(''); var storeDirDraft = storeDirDraftState[0]; var setStoreDirDraft = storeDirDraftState[1]
        var storeDirErrorState = useState(''); var storeDirError = storeDirErrorState[0]; var setStoreDirError = storeDirErrorState[1]
        var storeDirNoticeState = useState(''); var storeDirNotice = storeDirNoticeState[0]; var setStoreDirNotice = storeDirNoticeState[1]
        var storeDirSavingState = useState(false); var storeDirSaving = storeDirSavingState[0]; var setStoreDirSaving = storeDirSavingState[1]
        var storeDirPickingState = useState(false); var storeDirPicking = storeDirPickingState[0]; var setStoreDirPicking = storeDirPickingState[1]

        var selectedRef = useRef(null)
        selectedRef.current = selectedId
        var listCtrlRef = useRef(null)
        var detailCtrlRef = useRef(null)
        var actionCtrlRef = useRef(null)
        var uploadCtrlRef = useRef(null)
        var inputRef = useRef(null)
        var pollTimerRef = useRef(null)
        var listPollTimerRef = useRef(null)
        var reextractForRef = useRef(null)
        var lastLoadedIdRef = useRef(null)
        var batchCtrlRef = useRef(null)
        var batchLookupCtrlRef = useRef(null)
        var batchPollRef = useRef(null)
        var lastCheckedKeyRef = useRef('')

        var uploadActive = uploading || serverUploading
        var busy = uploadActive || generating || asking || batchRunning
        var anyFileBusy = files.some(function (file) { return file.busy === 'analyze' || file.busy === 'ask' })
        var dirBusy = busy || listLoading || detailLoading || anyFileBusy

        var refreshList = useCallback(function (preferId) {
          if (listCtrlRef.current) listCtrlRef.current.abort()
          if (listPollTimerRef.current) { clearTimeout(listPollTimerRef.current); listPollTimerRef.current = null }
          var ctrl = new AbortController()
          listCtrlRef.current = ctrl
          setListLoading(true)
          setListError('')
          request('/files', { signal: ctrl.signal }).then(function (data) {
            if (ctrl.signal.aborted) return
            var list = data && Array.isArray(data.files) ? data.files : []
            setFiles(list)
            setCheckedIds(function (ids) {
              var alive = ids.filter(function (id) { return list.some(function (item) { return item.id === id }) })
              return alive.length === ids.length ? ids : alive
            })
            if (data && typeof data.storeDir === 'string') setStoreDir(data.storeDir)
            setListLoading(false)
            if (data && data.uploadsInProgress === true) {
              setServerUploading(true)
              scheduleListPoll()
            } else {
              setServerUploading(false)
            }
            setSelectedId(function (current) {
              if (preferId && list.some(function (item) { return item.id === preferId })) return preferId
              if (current && list.some(function (item) { return item.id === current })) return current
              return list.length > 0 ? list[0].id : null
            })
          }).catch(function (error) {
            if (ctrl.signal.aborted || (error && error.name === 'AbortError')) return
            setListLoading(false)
            setServerUploading(false)
            setListError(errorMessage(error, t))
          })
        }, [t])

        function scheduleListPoll() {
          if (listPollTimerRef.current) clearTimeout(listPollTimerRef.current)
          listPollTimerRef.current = setTimeout(function () {
            listPollTimerRef.current = null
            refreshList(selectedRef.current)
          }, 2000)
        }

        function scheduleDetailPoll() {
          if (pollTimerRef.current) clearTimeout(pollTimerRef.current)
          pollTimerRef.current = setTimeout(function () {
            pollTimerRef.current = null
            setDetailNonce(function (n) { return n + 1 })
          }, 2500)
        }

        // Initial list fetch, then once per selection (and on retry).
        useEffect(function () {
          refreshList(null)
        }, [])

        useEffect(function () {
          return function () {
            if (listCtrlRef.current) listCtrlRef.current.abort()
            if (detailCtrlRef.current) detailCtrlRef.current.abort()
            if (pollTimerRef.current) { clearTimeout(pollTimerRef.current); pollTimerRef.current = null }
            if (listPollTimerRef.current) { clearTimeout(listPollTimerRef.current); listPollTimerRef.current = null }
            if (batchLookupCtrlRef.current) batchLookupCtrlRef.current.abort()
            if (batchPollRef.current) { clearTimeout(batchPollRef.current); batchPollRef.current = null }
            // Do not abort an in-flight upload/analyze/ask/batch on unmount: the
            // Host finishes it, and a re-mounted page discovers busy state and polls.
          }
        }, [])

        useEffect(function () {
          if (!busy) return undefined
          function onBeforeUnload(event) {
            event.preventDefault()
            event.returnValue = t('confirm.unload')
            return event.returnValue
          }
          window.addEventListener('beforeunload', onBeforeUnload)
          return function () { window.removeEventListener('beforeunload', onBeforeUnload) }
        }, [busy, t])

        useEffect(function () {
          try {
            if (checkedIds.length === 0) window.localStorage.removeItem(CHECKED_IDS_KEY)
            else window.localStorage.setItem(CHECKED_IDS_KEY, JSON.stringify(checkedIds))
          } catch (error) {}
        }, [checkedIds])

        // Restore the saved summary (and/or live task state) for this exact tick set.
        useEffect(function () {
          if (batchLookupCtrlRef.current) batchLookupCtrlRef.current.abort()
          if (batchPollRef.current) { clearTimeout(batchPollRef.current); batchPollRef.current = null }
          var key = checkedIds.join(',')
          var changed = lastCheckedKeyRef.current !== key
          if (changed) {
            lastCheckedKeyRef.current = key
            setBatchError('')
            setBatch(null)
          }
          if (checkedIds.length === 0) {
            setBatchRunning(false)
            return undefined
          }
          var ctrl = new AbortController()
          batchLookupCtrlRef.current = ctrl
          request('/batch?ids=' + encodeURIComponent(key), { signal: ctrl.signal }).then(function (data) {
            if (ctrl.signal.aborted) return
            setBatch(data && data.batch ? data.batch : null)
            if (data && data.busy === 'batch') {
              setBatchRunning(true)
              batchPollRef.current = setTimeout(function () {
                batchPollRef.current = null
                setBatchNonce(function (n) { return n + 1 })
              }, 2500)
            } else {
              setBatchRunning(false)
            }
          }).catch(function (error) {
            if (ctrl.signal.aborted || (error && error.name === 'AbortError')) return
            setBatchError(errorMessage(error, t))
          })
          return function () { ctrl.abort() }
        }, [checkedIds, batchNonce])
        useEffect(function () {
          if (detailCtrlRef.current) detailCtrlRef.current.abort()
          if (pollTimerRef.current) { clearTimeout(pollTimerRef.current); pollTimerRef.current = null }
          if (lastLoadedIdRef.current !== selectedId) {
            lastLoadedIdRef.current = selectedId
            setActionError('')
            setAskError('')
            setQuestion('')
          }
          if (!selectedId) {
            setDetail(null)
            setDetailLoading(false)
            setDetailError('')
            return undefined
          }
          var ctrl = new AbortController()
          detailCtrlRef.current = ctrl
          if (!(detail && detail.file && detail.file.id === selectedId)) {
            setDetail(null)
            setDetailLoading(true)
          }
          setDetailError('')
          var forceReextract = reextractForRef.current === selectedId
          reextractForRef.current = null
          request('/file?id=' + encodeURIComponent(selectedId) + (forceReextract ? '&reextract=1' : ''), { signal: ctrl.signal }).then(function (data) {
            if (ctrl.signal.aborted) return
            setDetail(data)
            if (data && typeof data.storeDir === 'string') setStoreDir(data.storeDir)
            setDetailLoading(false)
            if (data && data.file) {
              var updated = data.file
              setFiles(function (list) {
                return list.map(function (item) { return item.id === updated.id ? updated : item })
              })
            }
            if (data && data.busy === 'analyze') setGenerating(true)
            else if (data && data.busy === 'ask') setAsking(true)
            else if (!actionCtrlRef.current) {
              setGenerating(false)
              setAsking(false)
            }
            if (data && (data.busy === 'analyze' || data.busy === 'ask')) scheduleDetailPoll()
          }).catch(function (error) {
            if (ctrl.signal.aborted || (error && error.name === 'AbortError')) return
            setDetailLoading(false)
            setDetailError(errorMessage(error, t))
          })
          return function () {
            ctrl.abort()
            if (pollTimerRef.current) { clearTimeout(pollTimerRef.current); pollTimerRef.current = null }
          }
        }, [selectedId, detailNonce])

        function selectFile(id) {
          if (busy || id === selectedId) return
          setUploadError('')
          setSelectedId(id)
        }

        function pickFile() {
          if (busy) return
          setUploadError('')
          if (inputRef.current) inputRef.current.click()
        }

        function onFileChosen(event) {
          var file = event.target && event.target.files && event.target.files[0]
          event.target.value = ''
          if (!file) return
          if (!/\.(ppt|pptx|docx|md|markdown|txt)$/i.test(file.name)) {
            setUploadError(t('upload.invalidType'))
            return
          }
          setUploadError('')
          setGenerating(false)
          setActionError('')
          setUploading(true)
          if (uploadCtrlRef.current) uploadCtrlRef.current.abort()
          var ctrl = new AbortController()
          uploadCtrlRef.current = ctrl
          request('/upload?name=' + encodeURIComponent(file.name), {
            method: 'POST',
            headers: { 'content-type': 'application/octet-stream' },
            body: file,
            signal: ctrl.signal,
          }).then(function (data) {
            if (ctrl.signal.aborted) return
            setUploading(false)
            var newId = data && data.file && data.file.id ? data.file.id : null
            if (newId && data.file) {
              setFiles(function (list) {
                var rest = list.filter(function (item) { return item.id !== newId })
                return [data.file].concat(rest)
              })
            }
            refreshList(newId)
          }).catch(function (error) {
            setUploading(false)
            if (error && error.name === 'AbortError') {
              setUploadError(t('upload.cancelled'))
              return
            }
            setUploadError(errorMessage(error, t))
          }).finally(function () {
            if (uploadCtrlRef.current === ctrl) uploadCtrlRef.current = null
          })
        }

        function generate() {
          if (!selectedId || busy) return
          var id = selectedId
          setActionError('')
          setAskError('')
          setGenerating(true)
          if (actionCtrlRef.current) actionCtrlRef.current.abort()
          var ctrl = new AbortController()
          actionCtrlRef.current = ctrl
          request('/analyze', {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ id: id }),
            signal: ctrl.signal,
          }).then(function (data) {
            if (ctrl.signal.aborted) return
            if (selectedRef.current === id) {
              setDetail(data)
              if (data && data.file) {
                var updated = data.file
                setFiles(function (list) {
                  return list.map(function (item) { return item.id === updated.id ? updated : item })
                })
              }
            }
          }).catch(function (error) {
            if (error && error.name === 'AbortError') return
            setActionError(errorMessage(error, t))
          }).finally(function () {
            if (actionCtrlRef.current === ctrl) {
              actionCtrlRef.current = null
              setGenerating(false)
            }
          })
        }

        function ask() {
          if (!selectedId || busy) return
          var text = question.trim()
          if (text === '') {
            setAskError(t('chat.requireQuestion'))
            return
          }
          var id = selectedId
          setAskError('')
          setAsking(true)
          if (actionCtrlRef.current) actionCtrlRef.current.abort()
          var ctrl = new AbortController()
          actionCtrlRef.current = ctrl
          request('/ask', {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ id: id, question: text }),
            signal: ctrl.signal,
          }).then(function (data) {
            if (ctrl.signal.aborted) return
            if (selectedRef.current === id) {
              setDetail(data)
              setQuestion('')
              setAskError('')
              if (data && data.file) {
                var updated = data.file
                setFiles(function (list) {
                  return list.map(function (item) { return item.id === updated.id ? updated : item })
                })
              }
            }
          }).catch(function (error) {
            if (error && error.name === 'AbortError') return
            setAskError(errorMessage(error, t))
          }).finally(function () {
            if (actionCtrlRef.current === ctrl) {
              actionCtrlRef.current = null
              setAsking(false)
            }
          })
        }

        function onQuestionKeyDown(event) {
          if (event.key !== 'Enter' || event.shiftKey) return
          if (event.nativeEvent && (event.nativeEvent.isComposing || event.keyCode === 229)) return
          event.preventDefault()
          if (!asking && !generating) ask()
        }

        function cancelUpload() {
          if (!uploadCtrlRef.current) return
          setUploadError(t('upload.cancelled'))
          setUploading(false)
          uploadCtrlRef.current.abort()
        }

        function cancelAction() {
          if (!selectedId || (!generating && !asking)) return
          var wasGenerating = generating
          var local = actionCtrlRef.current
          if (local) {
            if (wasGenerating) setActionError(t('action.cancelled'))
            else setAskError(t('action.cancelled'))
            local.abort()
            return
          }
          // A task started before this page was re-mounted is still owned by the
          // Host; ask the Host to cancel it instead of silently giving up on it.
          var id = selectedId
          setGenerating(false)
          setAsking(false)
          request('/cancel', {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ id: id }),
          }).then(function (data) {
            if (data && data.cancelled) {
              if (wasGenerating) setActionError(t('action.cancelled'))
              else setAskError(t('action.cancelled'))
            }
            setDetailNonce(function (n) { return n + 1 })
          }).catch(function (error) {
            setActionError(errorMessage(error, t))
            setDetailNonce(function (n) { return n + 1 })
          })
        }

        function retryExtraction() {
          if (!selectedId || detailLoading) return
          reextractForRef.current = selectedId
          setDetailLoading(true)
          setDetailNonce(function (n) { return n + 1 })
        }

        function toggleChecked(id) {
          if (busy) return
          setBatchError('')
          if (checkedIds.indexOf(id) >= 0) {
            setCheckedIds(checkedIds.filter(function (item) { return item !== id }))
            return
          }
          if (checkedIds.length >= MAX_SELECTED_FILES) {
            setBatchError(t('batch.tooMany', { max: MAX_SELECTED_FILES }))
            return
          }
          setCheckedIds(checkedIds.concat([id]))
        }

        function toggleAllChecked() {
          if (busy || files.length === 0) return
          setBatchError('')
          var allChecked = files.every(function (file) { return checkedIds.indexOf(file.id) >= 0 })
          if (allChecked) { setCheckedIds([]); return }
          if (files.length > MAX_SELECTED_FILES) {
            setCheckedIds(files.slice(0, MAX_SELECTED_FILES).map(function (file) { return file.id }))
            setBatchError(t('batch.tooMany', { max: MAX_SELECTED_FILES }))
            return
          }
          setCheckedIds(files.map(function (file) { return file.id }))
        }

        function openStoreDirEditor() { if (dirBusy || storeDirSaving || storeDirPicking) return; setStoreDirDraft(storeDir); setStoreDirError(''); setStoreDirNotice(''); setStoreDirEditing(true) }
        function cancelStoreDirEdit() { if (!storeDirSaving) { setStoreDirEditing(false); setStoreDirError(''); setStoreDirDraft('') } }
        function pickStoreDir() {
          if (dirBusy || storeDirSaving || storeDirPicking) return
          if (typeof pickDirectory !== 'function') { setStoreDirError(t('storeDir.errorPick')); return }
          setStoreDirError(''); setStoreDirPicking(true)
          Promise.resolve().then(function () { return pickDirectory() }).then(function (selected) { if (typeof selected === 'string' && selected.trim() !== '') setStoreDirDraft(selected) }).catch(function () { setStoreDirError(t('storeDir.errorPick')) }).finally(function () { setStoreDirPicking(false) })
        }
        function storeDirFailure(error) {
          var map = { BAD_PATH: 'storeDir.errorBadPath', BUSY: 'storeDir.errorBusy', STORE_NOT_DIRECTORY: 'storeDir.errorNotDir', STORE_UNWRITABLE: 'storeDir.errorUnwritable', SETTINGS_SAVE_FAILED: 'storeDir.errorSave' }
          return error && map[error.code] ? t(map[error.code]) : errorMessage(error, t)
        }
        function saveStoreDir() {
          if (dirBusy || storeDirSaving || storeDirPicking) return
          var next = storeDirDraft.trim(); if (next === '') { setStoreDirError(t('storeDir.requirePath')); return }
          setStoreDirError(''); setStoreDirSaving(true)
          request('/store-dir', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path: next }) }).then(function (data) {
            if (data && typeof data.storeDir === 'string') setStoreDir(data.storeDir)
            setStoreDirEditing(false); setStoreDirDraft(''); setStoreDirNotice(t('storeDir.switched'))
            setSelectedId(null); setDetail(null); setDetailLoading(false); setDetailError(''); setCheckedIds([]); setBatch(null); setBatchError('')
            try { window.localStorage.removeItem(CHECKED_IDS_KEY) } catch (error) {}
            refreshList(null)
          }).catch(function (error) { setStoreDirError(storeDirFailure(error)) }).finally(function () { setStoreDirSaving(false) })
        }

        function generateBatch() {
          if (checkedIds.length === 0 || busy) return
          var ids = checkedIds.slice()
          setBatchError('')
          setBatchRunning(true)
          if (batchLookupCtrlRef.current) batchLookupCtrlRef.current.abort()
          if (batchPollRef.current) { clearTimeout(batchPollRef.current); batchPollRef.current = null }
          if (batchCtrlRef.current) batchCtrlRef.current.abort()
          var ctrl = new AbortController()
          batchCtrlRef.current = ctrl
          request('/batch', {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ ids: ids }),
            signal: ctrl.signal,
          }).then(function (data) {
            if (ctrl.signal.aborted) return
            setBatch(data && data.batch ? data.batch : null)
            setBatchRunning(false)
          }).catch(function (error) {
            if (error && error.name === 'AbortError') return
            if (ctrl.signal.aborted) return
            setBatchRunning(false)
            setBatchError(errorMessage(error, t))
          }).finally(function () {
            if (batchCtrlRef.current === ctrl) batchCtrlRef.current = null
          })
        }

        function cancelBatch() {
          if (!batchRunning) return
          var local = batchCtrlRef.current
          setBatchRunning(false)
          setBatchError(t('batch.cancelled'))
          if (local) { local.abort(); return }
          request('/cancel', {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ ids: checkedIds }),
          }).then(function (data) {
            if (data && data.cancelled === false) setBatchError('')
            setBatchNonce(function (n) { return n + 1 })
          }).catch(function (error) {
            setBatchError(errorMessage(error, t))
            setBatchNonce(function (n) { return n + 1 })
          })
        }
        // A detail fetched for the previous selection must not paint under the new one.
        var activeDetail = detail && detail.file && detail.file.id === selectedId ? detail : null
        var selectedFile = null
        if (activeDetail) selectedFile = activeDetail.file
        else if (selectedId) {
          for (var fi = 0; fi < files.length; fi++) {
            if (files[fi].id === selectedId) { selectedFile = files[fi]; break }
          }
        }

        var fileListContent
        if (listLoading && files.length === 0) {
          fileListContent = h('div', { className: 'dshr-placeholder' }, t('library.loading'))
        } else if (files.length === 0) {
          fileListContent = h('div', { className: 'dshr-empty' },
            h('div', { className: 'dshr-emptyIcon' }, h(IconDoc, { size: 32 })),
            h('div', { className: 'dshr-emptyTitle' }, t('library.emptyTitle')),
            h('div', { className: 'dshr-emptyHint' }, t('library.emptyHint')))
        } else {
          fileListContent = h('ul', { className: 'dshr-fileList' }, files.map(function (file) {
            var active = file.id === selectedId
            var checked = checkedIds.indexOf(file.id) >= 0
            return h('li', { key: file.id },
              h('div', { className: 'dshr-fileItem' },
                h('input', {
                  type: 'checkbox',
                  className: 'dshr-check',
                  checked: checked,
                  disabled: busy,
                  'aria-label': t('batch.checkLabel', { name: file.name }),
                  title: t('batch.checkLabel', { name: file.name }),
                  onChange: function () { toggleChecked(file.id) },
                }),
                h('button', {
                  type: 'button',
                  className: 'dshr-fileRow' + (active ? ' dshr-fileRowActive' : ''),
                  'aria-current': active ? 'true' : undefined,
                  title: file.name,
                  disabled: busy,
                  onClick: function () { selectFile(file.id) },
                },
                h('span', { className: 'dshr-fileName' }, file.name),
                h('span', { className: 'dshr-fileMeta' }, fileMetaText(file, t)))))
          }))
        }

        var checkedCount = checkedIds.length
        var allChecked = files.length > 0 && files.every(function (file) { return checkedIds.indexOf(file.id) >= 0 })

        var library = h('aside', { className: 'dshr-library', 'aria-label': t('library.title') },
          h('div', { className: 'dshr-card dshr-libraryCard' },
            h('div', { className: 'dshr-libHead' },
              h('div', { className: 'dshr-libTitleRow' },
                h('h2', { className: 'dshr-sectionTitle' }, t('library.title')),
                files.length > 0 ? h('span', { className: 'dshr-count' }, t('library.count', { count: files.length })) : null),
              h('div', { className: 'dshr-libActions' },
                h('button', {
                  type: 'button',
                  className: 'dshr-btn dshr-btnPrimary',
                  onClick: pickFile,
                  disabled: busy,
                }, h(IconUpload, { size: 14 }), uploadActive ? t('library.uploading') : t('library.upload')),
                h('button', {
                  type: 'button',
                  className: 'dshr-btn dshr-iconBtn',
                  onClick: function () { refreshList(selectedId) },
                  disabled: busy || listLoading || uploading,
                  title: t('library.refresh'),
                  'aria-label': t('library.refresh'),
                }, h(IconRefresh, { size: 15 })))),
            h('p', { className: 'dshr-hint' }, t('library.accept')),
            h('div', { className: 'dshr-batchBox' + (checkedCount > 0 ? ' dshr-batchBoxActive' : '') },
              h('div', { className: 'dshr-batchRow' },
                h('span', null, t('batch.selected', { count: checkedCount })),
                h('button', {
                  type: 'button',
                  className: 'dshr-linkBtn',
                  onClick: toggleAllChecked,
                  disabled: busy || files.length === 0,
                }, allChecked ? t('batch.clearAll') : t('batch.selectAll'))),
              h('button', {
                type: 'button',
                className: 'dshr-btn dshr-btnPrimary dshr-batchBtn',
                onClick: generateBatch,
                disabled: busy || checkedCount === 0,
              }, t('batch.generate', { count: checkedCount })),
              h('p', { className: 'dshr-batchHint' }, t('batch.hint'))),
            h('input', {
              ref: inputRef,
              type: 'file',
              accept: '.ppt,.pptx,.md,.markdown,.txt,.docx,application/vnd.ms-powerpoint,application/vnd.openxmlformats-officedocument.presentationml.presentation,text/markdown,text/plain,application/vnd.openxmlformats-officedocument.wordprocessingml.document',
              style: { display: 'none' },
              onChange: onFileChosen,
              tabIndex: -1,
              'aria-hidden': true,
            }),
            uploadActive ? h('div', { className: 'dshr-progressWrap' },
              h(ProgressBar, { label: t('library.uploading') }),
              h('div', { className: 'dshr-generatingRow' },
                h('span', null, t('library.uploading')),
                uploading ? h('button', { type: 'button', className: 'dshr-linkBtn', onClick: cancelUpload }, t('action.cancel')) : null)) : null,
            uploadError ? h('div', { className: 'dshr-error', role: 'alert' }, uploadError) : null,
            listError ? h('div', { className: 'dshr-error', role: 'alert' },
              h('span', null, listError),
              h('button', { type: 'button', className: 'dshr-linkBtn', onClick: function () { refreshList(selectedId) }, disabled: busy }, t('library.retry'))) : null,
            fileListContent,
            h('div', { className: 'dshr-libFoot' },
              h('div', { className: 'dshr-storeHead' },
                h('span', { className: 'dshr-localLabel' }, t('storeDir.label')),
                h('button', { type: 'button', className: 'dshr-linkBtn', onClick: openStoreDirEditor, disabled: dirBusy || storeDirEditing || storeDirSaving || storeDirPicking, title: dirBusy ? t('storeDir.busy') : t('storeDir.change') }, t('storeDir.change'))),
              h('code', { className: 'dshr-path', title: storeDir }, storeDir || '…'),
              dirBusy ? h('div', { className: 'dshr-storeBusy' }, t('storeDir.busy')) : null,
              storeDirNotice ? h('div', { className: 'dshr-storeNotice', role: 'status' }, storeDirNotice) : null,
              storeDirEditing ? h('div', { className: 'dshr-storeEditor' },
                h('label', { className: 'dshr-localLabel', htmlFor: 'dshr-store-dir-input' }, t('storeDir.editLabel')),
                h('input', { id: 'dshr-store-dir-input', className: 'dshr-input', type: 'text', value: storeDirDraft, placeholder: t('storeDir.placeholder'), disabled: storeDirSaving || storeDirPicking, spellCheck: false, autoComplete: 'off', onChange: function (event) { setStoreDirDraft(event.target.value) }, onKeyDown: function (event) { if (event.key === 'Enter') { event.preventDefault(); saveStoreDir() } } }),
                h('div', { className: 'dshr-storeActions' },
                  h('button', { type: 'button', className: 'dshr-btn', onClick: pickStoreDir, disabled: dirBusy || storeDirSaving || storeDirPicking }, t('storeDir.pick')),
                  h('button', { type: 'button', className: 'dshr-btn dshr-btnPrimary', onClick: saveStoreDir, disabled: dirBusy || storeDirSaving || storeDirPicking }, storeDirSaving ? t('storeDir.saving') : t('storeDir.save')),
                  h('button', { type: 'button', className: 'dshr-btn', onClick: cancelStoreDirEdit, disabled: storeDirSaving }, t('action.cancel'))),
                h('p', { className: 'dshr-storeNote' }, t('storeDir.note')),
                storeDirError ? h('div', { className: 'dshr-error', role: 'alert' }, storeDirError) : null) : null,
              h('div', { className: 'dshr-privacy' }, t('library.privacy')))))

        var detailContent
        if (!selectedId) {
          detailContent = h('div', { className: 'dshr-empty' },
            h('div', { className: 'dshr-emptyIcon' }, h(IconDoc, { size: 32 })),
            h('div', { className: 'dshr-emptyTitle' }, t('detail.selectTitle')),
            h('div', { className: 'dshr-emptyHint' }, t('detail.selectHint')))
        } else {
          var ex = selectedFile && selectedFile.extraction ? selectedFile.extraction : null
          var analysis = activeDetail && activeDetail.analysis ? activeDetail.analysis : null
          var chat = activeDetail && Array.isArray(activeDetail.chat) ? activeDetail.chat : []
          var headMeta = detailLoading
            ? t('detail.extracting')
            : fileMetaText(selectedFile || { extraction: null, hasAnalysis: false, chatCount: 0 }, t)
          var head = h('div', { className: 'dshr-detailHead' },
            h('div', { className: 'dshr-detailTitleWrap' },
              h('h2', { className: 'dshr-detailName', title: selectedFile ? selectedFile.name : '' }, selectedFile ? selectedFile.name : ''),
              h('div', { className: 'dshr-detailMeta' }, headMeta)),
            ex && ex.ok ? h('button', {
              type: 'button',
              className: 'dshr-btn dshr-btnPrimary',
              onClick: generate,
              disabled: busy || detailLoading,
            }, h(IconSpark, { size: 14 }), generating ? t('detail.generatingShort') : (analysis ? t('detail.regenerate') : t('detail.generate'))) : null)

          var body = null
          if (detailLoading) {
            body = h('div', { className: 'dshr-loadingBlock' },
              h('div', { className: 'dshr-progressWrap' }, h(ProgressBar, { label: t('detail.extracting') })),
              h('div', null, t('detail.extracting')))
          } else if (detailError) {
            body = h('div', { className: 'dshr-error', role: 'alert' },
              h('span', null, detailError),
              h('button', { type: 'button', className: 'dshr-linkBtn', onClick: function () { setDetailNonce(function (n) { return n + 1 }) } }, t('action.retry')))
          } else if (activeDetail) {
            var exNow = activeDetail.file ? activeDetail.file.extraction : null
            if (!exNow || exNow.ok !== true) {
              body = h('div', { className: 'dshr-extractFail' },
                h('div', { className: 'dshr-warnTitle' }, t('detail.extractFailed')),
                h('div', { className: 'dshr-warnBody' }, exNow && exNow.error ? exNow.error : t('error.unknown')),
                h('div', { className: 'dshr-extractActions' },
                  h('button', { type: 'button', className: 'dshr-btn', onClick: retryExtraction, disabled: busy || detailLoading }, t('action.reextract'))))
            } else {
              var notes = []
              if (exNow.warnings && exNow.warnings.length > 0) {
                notes.push(h('div', { key: 'warn', className: 'dshr-note dshr-noteWarn' }, exNow.warnings.join(' ')))
              }
              if (analysis) {
                if (analysis.generatedAt || (analysis.model && analysis.model.model)) {
                  var generatedText = analysis.generatedAt ? t('detail.generatedAt', { time: formatTime(analysis.generatedAt) }) : ''
                  var modelText = analysis.model && analysis.model.model ? t('detail.model', { model: analysis.model.model }) : ''
                  notes.push(h('div', { key: 'meta', className: 'dshr-note' }, [generatedText, modelText].filter(Boolean).join(' · ')))
                }
                if (analysis.deckTruncated) {
                  notes.push(h('div', { key: 'trunc', className: 'dshr-note dshr-noteWarn' }, t('detail.truncated')))
                }
                notes.push(h('article', { key: 'notes', className: 'dshr-markdown', style: { marginTop: '16px' } }, h(MarkdownView, { text: analysis.content })))
              } else {
                notes.push(h('div', { key: 'empty', className: 'dshr-empty dshr-emptySmall' },
                  h('div', { className: 'dshr-emptyTitle' }, t('detail.emptyTitle')),
                  h('div', { className: 'dshr-emptyHint' }, t('detail.emptyHint'))))
              }

              var chatSection
              if (analysis) {
                var msgs = chat.map(function (message, idx) {
                  var mine = message.role === 'user'
                  return h('div', { key: 'm' + idx, className: 'dshr-msg ' + (mine ? 'dshr-msgUser' : 'dshr-msgAssistant') },
                    h('div', { className: 'dshr-msgWho' }, mine ? t('chat.you') : t('chat.assistant')),
                    mine
                      ? h('div', { className: 'dshr-msgBody dshr-msgBodyUser' }, message.content)
                      : h('div', { className: 'dshr-msgBody' }, h(MarkdownView, { text: message.content })))
                })
                chatSection = h('section', { className: 'dshr-chat', 'aria-label': t('detail.chatTitle') },
                  h('h3', { className: 'dshr-chatTitle' }, t('detail.chatTitle')),
                  chat.length > 0 ? h('div', { className: 'dshr-chatList' }, msgs) : h('div', { className: 'dshr-chatEmpty' }, t('chat.empty')),
                  asking ? h(React.Fragment, null,
                    h('div', { className: 'dshr-chatPending' },
                      h(ProgressBar, { label: t('chat.sending') }),
                      h('span', null, t('chat.sending')),
                      h('button', { type: 'button', className: 'dshr-linkBtn', onClick: cancelAction }, t('action.cancel'))),
                    h('div', { className: 'dshr-note' }, t('detail.busyHint'))) : null,
                  askError ? h('div', { className: 'dshr-error dshr-chatError', role: 'alert' }, askError) : null,
                  h('div', { className: 'dshr-composer' },
                    h('textarea', {
                      className: 'dshr-textarea',
                      rows: 2,
                      value: question,
                      placeholder: t('chat.placeholder'),
                      'aria-label': t('chat.placeholder'),
                      disabled: busy,
                      onChange: function (event) { setQuestion(event.target.value) },
                      onKeyDown: onQuestionKeyDown,
                    }),
                    h('button', {
                      type: 'button',
                      className: 'dshr-btn dshr-btnPrimary',
                      onClick: ask,
                      disabled: busy || question.trim() === '',
                    }, h(IconSend, { size: 14 }), t('chat.send'))))
              } else {
                chatSection = h('section', { className: 'dshr-chat', 'aria-label': t('detail.chatTitle') },
                  h('h3', { className: 'dshr-chatTitle' }, t('detail.chatTitle')),
                  h('div', { className: 'dshr-chatLocked' }, t('detail.chatNeedAnalysis')))
              }
              body = h(React.Fragment, null, notes, chatSection)
            }
          }

          detailContent = h(React.Fragment, null,
            head,
            generating ? h('div', { className: 'dshr-generating' },
              h('div', { className: 'dshr-progressWrap' }, h(ProgressBar, { label: t('detail.generating') })),
              h('div', { className: 'dshr-generatingRow' },
                h('span', null, t('detail.generating')),
                h('button', { type: 'button', className: 'dshr-linkBtn', onClick: cancelAction }, t('action.cancel'))),
              h('div', { className: 'dshr-note' }, t('detail.busyHint'))) : null,
            actionError ? h('div', { className: 'dshr-error', role: 'alert' }, actionError) : null,
            body)
        }

        var detailCard = h('section', { className: 'dshr-detail', 'aria-label': selectedFile ? selectedFile.name : t('page.title') },
          h('div', { className: 'dshr-card dshr-detailCard' }, detailContent))

        var batchMatches = Boolean(batch && Array.isArray(batch.ids) && batch.ids.length === checkedCount
          && checkedIds.every(function (id) { return batch.ids.indexOf(id) >= 0 }))
        var activeBatch = batchMatches ? batch : null
        var batchPanel = null
        if (checkedCount > 0 && (batchRunning || activeBatch || batchError)) {
          var batchMetaParts = []
          if (activeBatch && activeBatch.generatedAt) batchMetaParts.push(t('detail.generatedAt', { time: formatTime(activeBatch.generatedAt) }))
          if (activeBatch && activeBatch.model && activeBatch.model.model) batchMetaParts.push(t('detail.model', { model: activeBatch.model.model }))
          batchPanel = h('section', { className: 'dshr-detail', 'aria-label': t('batch.title', { count: checkedCount }) },
            h('div', { className: 'dshr-card dshr-batchCard' },
              h('div', { className: 'dshr-detailHead' },
                h('div', { className: 'dshr-detailTitleWrap' },
                  h('h2', { className: 'dshr-detailName' }, t('batch.title', { count: checkedCount })),
                  batchMetaParts.length > 0 ? h('div', { className: 'dshr-batchMeta' }, batchMetaParts.join(' · ')) : null),
                activeBatch ? h('button', { type: 'button', className: 'dshr-btn', onClick: generateBatch, disabled: busy }, t('detail.regenerate')) : null),
              activeBatch && Array.isArray(activeBatch.sources) ? h('div', { className: 'dshr-batchSources' },
                t('batch.includes') + activeBatch.sources.map(function (source) {
                  return '《' + source.name + '》' + (source.truncated ? '（已节选）' : '')
                }).join('、')) : null,
              activeBatch && activeBatch.truncated ? h('div', { className: 'dshr-note dshr-noteWarn' }, t('batch.truncated')) : null,
              batchRunning ? h('div', { className: 'dshr-generating' },
                h('div', { className: 'dshr-progressWrap' }, h(ProgressBar, { label: t('batch.generating', { count: checkedCount }) })),
                h('div', { className: 'dshr-generatingRow' },
                  h('span', null, t('batch.generating', { count: checkedCount })),
                  h('button', { type: 'button', className: 'dshr-linkBtn', onClick: cancelBatch }, t('action.cancel'))),
                h('div', { className: 'dshr-note' }, t('detail.busyHint'))) : null,
              batchError ? h('div', { className: 'dshr-error', role: 'alert' }, batchError) : null,
              activeBatch ? h('article', { className: 'dshr-markdown', style: { marginTop: '16px' } }, h(MarkdownView, { text: activeBatch.content })) : null
            )
          )
        }

        return h('div', { className: 'dshr-page' },
          h('style', null, CSS),
          h('div', { className: 'dshr-stack' },
            h('header', { className: 'dshr-header' },
              h('button', { type: 'button', className: 'dshr-back', onClick: close },
                h(IconBack, { size: 14 }), t('page.back')),
              h('div', { className: 'dshr-heading' },
                h('h1', { className: 'dshr-title' }, t('page.title')),
                h('p', { className: 'dshr-subtitle' }, t('page.subtitle')))),
            h('div', { className: 'dshr-layout' }, library, h('div', { className: 'dshr-detail' }, batchPanel, detailCard))))
      }

      return {
        inject: ['slots', 'layout', 'locale', 'uiWorkspace'],
        apply: function (ctx) {
          ctx.effect(function () { return ctx.locale.register(NS, { zh: zh, en: en }) }, 'ppt-review-assistant: dictionaries')
          var t = ctx.locale.bind(NS)

          ctx.slots.inject('main', function () {
            return ctx.slots.register({
              name: 'main',
              key: PANEL_ID,
              locale: NS,
              inject: function () {
                return {
                  close: function () {
                    try { ctx.layout.selectPanel(null) } catch (error) { ctx.logger && ctx.logger.warn && ctx.logger.warn(error) }
                  },
                  pickDirectory: function () {
                    return ctx.uiWorkspace && typeof ctx.uiWorkspace.pickDirectory === 'function' ? ctx.uiWorkspace.pickDirectory() : Promise.reject(new Error('DIRECTORY_PICKER_UNAVAILABLE'))
                  },
                }
              },
            }, ReviewPage)
          })

          ctx.slots.inject('sidebar.panellist', function () {
            return ctx.slots.register({
              name: 'sidebar.panellist',
              id: PANEL_ID,
              order: 40,
              label: function () { return t('panel.label') },
              locale: NS,
            }, ReviewPanelIcon)
          })

          // Leaving a panel whose registration disappears would strand the main
          // column; reset only when this plugin's panel is the selected one.
          ctx.effect(function () {
            return function () {
              try {
                if (ctx.layout.panelInfo.getSnapshot().activePanelId === PANEL_ID) ctx.layout.selectPanel(null)
              } catch (error) { /* layout may already be disposed with the app */ }
            }
          }, 'ppt-review-assistant: leave panel on dispose')
        },
      }
    },
  })
})()
