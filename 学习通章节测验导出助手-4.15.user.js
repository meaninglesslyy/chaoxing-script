// ==UserScript==
// @name         学习通题目导出助手
// @namespace    http://tampermonkey.net/
// @version      4.15
// @description  本脚本专为超星学习通（chaoxing.com）作业/考试/章节测验查看页面设计，旨在将网页上的题目高保真地转化为可编辑的文档（支持题目解析）
// @author       spikeding
// @license MIT
// @match      *://mooc1.chaoxing.com/mooc2/work/view*
// @match      *://mooc1-api.chaoxing.com/mooc-ans/mooc2/work/view*
// @match      *://mooc1.chaoxing.com/exam-ans/exam/test/reVersionPaperMarkContentNew*
// @match      *://mooc1.chaoxing.com/mooc-ans/mooc2/work/*
// @match      *://mooc1-api.chaoxing.com/mooc-ans/mooc2/work/*
// @match      *://mooc1.chaoxing.com/mycourse/studentstudy*
// @match      *://mooc2-ans.chaoxing.com/mooc2-ans/mycourse/stu*
// @grant        GM_addStyle
// @grant        GM_setClipboard
// @require      https://unpkg.com/docx@7.1.1/build/index.js
// @require      https://unpkg.com/file-saver@2.0.5/dist/FileSaver.min.js
// @require      https://unpkg.com/xlsx@0.17.0/dist/xlsx.full.min.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js
// ==/UserScript==

(function() {
    'use strict';

    let parsedData = [];
    let pageMode = 'homework';

    function detectPageMode() {
        if (window.location.href.includes('mooc2-ans.chaoxing.com') && window.location.href.includes('mycourse/stu')) {
            return 'inclass';
        }
        if (window.location.href.includes('/mycourse/studentstudy')) {
            return 'quiz';
        }
        return 'homework';
    }

    pageMode = detectPageMode();

    // 页面加载时自动初始化字体映射
    if (pageMode === 'quiz') {
        setTimeout(() => initFontMapping(), 1000);
    }

    // ========== 字体解码系统 ==========
    // 内置映射表覆盖所有已知字体混淆字符
    // 同一课程/同一学校通常共用相同的字体文件

    // 从页面提取字体 base64
    function extractFontBase64(doc) {
        const styles = doc.querySelectorAll('style');
        for (const s of styles) {
            if (s.textContent.includes('font-cxsecret')) {
                const m = s.textContent.match(/base64,([A-Za-z0-9+/=]+)/);
                if (m) return m[1];
            }
        }
        return null;
    }

    function findFontInFrames(doc, depth) {
        if (depth > 5) return null;
        const b64 = extractFontBase64(doc);
        if (b64) return b64;
        const iframes = doc.querySelectorAll('iframe');
        for (const iframe of iframes) {
            try {
                const innerDoc = iframe.contentDocument || iframe.contentWindow.document;
                if (!innerDoc) continue;
                const r = findFontInFrames(innerDoc, depth + 1);
                if (r) return r;
            } catch(e) { continue; }
        }
        return null;
    }

    // 解析 TTF cmap 表
    function parseTTFCmap(base64) {
        const bytes = atob(base64);
        const buf = new Uint8Array(bytes.length);
        for (let i = 0; i < bytes.length; i++) buf[i] = bytes.charCodeAt(i);
        const r16 = o => (buf[o] << 8) | buf[o + 1];
        const r32 = o => (buf[o] << 24) | (buf[o+1] << 16) | (buf[o+2] << 8) | buf[o+3];

        function parseFmt4(off) {
            const segCount = r16(off + 6) / 2;
            const endOff = off + 14, startOff = endOff + segCount * 2 + 2;
            const deltaOff = startOff + segCount * 2, rangeOff = deltaOff + segCount * 2;
            const codepoints = [];
            for (let i = 0; i < segCount; i++) {
                const end = r16(endOff + i * 2), start = r16(startOff + i * 2);
                for (let c = start; c <= end; c++) {
                    if (c > 0x20 && c < 0xFFFF) codepoints.push(c);
                }
            }
            return codepoints;
        }

        const numTables = r16(4);
        let cmapOff = -1;
        for (let i = 0; i < numTables; i++) {
            const o = 12 + i * 16;
            if (buf[o]==99 && buf[o+1]==109 && buf[o+2]==97 && buf[o+3]==112) { cmapOff = r32(o + 8); break; }
        }
        if (cmapOff < 0) return [];
        const numSub = r16(cmapOff + 2);
        let subOff = cmapOff + 4;
        for (let i = 0; i < numSub; i++) {
            if (r16(subOff) === 3 && r16(subOff + 2) === 1) return parseFmt4(cmapOff + r32(subOff + 4));
            subOff += 8;
        }
        return [];
    }

    // 内置字体映射表 - 从已知字体校准
    // 乱码字 → 正确字，覆盖常见章测字体
    const FONT_DECODE_MAP = {
        '凘':'加','嘷':'界','嘹':'百','嘺':'题','嘻':'定','嘼':'是','嘽':'确',
        '嘾':'硬','噀':'展','噂':'智','噃':'平','噄':'发','噆':'发','噇':'开',
        '噈':'放','噉':'合','噊':'中','噋':'心','噌':'近','噍':'义','噎':'国',
        '噏':'心','噐':'领','噑':'坚','噒':'核','噕':'思','噖':'想','噗':'主',
        '噙':'特','噚':'思','噞':'十','噡':'和','噢':'论','噣':'绕','噤':'论',
        '噧':'大','噩':'建','噫':'领','噬':'设','噭':'四','噮':'的','噰':'么',
        '噱':'现','噳':'实','噵':'色','噶':'社','噸':'至','噹':'阶','噺':'体',
        '噻':'五','噼':'位','噽':'一','噾':'贯','噿':'天','嚁':'下','嚂':'慧',
        '嚃':'协','嚄':'邦','嚆':'人','嚈':'文','嚉':'自','嚊':'自','嚎':'进',
        '嚏':'命','嚑':'构','嚒':'共','嚓':'类','嚖':'一','嚗':'四','嚚':'最',
        '嚛':'本','嚜':'质','嚞':'国','嚟':'治','嚠':'党','嚡':'制','嚢':'民',
        '嚣':'器','嚤':'任','嚦':'务','嚧':'善','嚪':'进','嚬':'理','嚭':'美',
        '嚰':'兴','嚱':'军','嚴':'胜','嚵':'根','嚸':'至','嚹':'幸','嚺':'密',
        '嚻':'统','嚼':'治','嚽':'外','嚿':'新','圷':'化','孃':'独','惡':'硬',
        '沌':'略','潶':'与','璪':'什','瘚':'会',
    };

    // 检查字体是否已知
    function checkFontMatch() {
        try {
            const b64 = findFontInFrames(document, 0);
            if (!b64) return 0;
            const codepoints = parseTTFCmap(b64);
            let known = 0;
            for (const cp of codepoints) {
                if (FONT_DECODE_MAP[String.fromCodePoint(cp)]) known++;
            }
            return codepoints.length > 0 ? Math.round(known / codepoints.length * 100) : 0;
        } catch(e) { return 0; }
    }

    async function initFontMapping() {
        const matchRate = checkFontMatch();
        if (matchRate > 80) {
            addLog('字体解码：内置映射覆盖 ' + matchRate + '%');
        } else if (matchRate > 0) {
            addLog('警告：内置映射仅覆盖 ' + matchRate + '%，部分字符可能乱码');
        } else {
            addLog('警告：未识别字体，可能出现乱码');
        }
    }

    function decodeText(text) {
        if (!text) return text;
        let result = text;
        for (const [g, r] of Object.entries(FONT_DECODE_MAP)) result = result.split(g).join(r);
        return result;
    }

    function isUsableImageUrl(url) {
        return !!url && !url.startsWith('data:') && !url.includes('face') && !url.includes('avatar');
    }

    // 从元素中提取图片 URL 列表
    function extractImages(container) {
        const imgs = [];
        if (!container) return imgs;
        container.querySelectorAll('img').forEach(img => {
            const url = img.getAttribute('data-original') || img.src;
            if (isUsableImageUrl(url)) {
                const isFormula = isFormulaImage(img);
                imgs.push({ src: url, alt: img.alt || '', isFormula, formula: isFormula ? getFormulaText(img) : '' });
            }
        });
        return imgs;
    }

    // 判断是否为公式图片（LaTeX 渲染图）
    function isFormulaImage(img) {
        const cls = typeof img.className === 'string' ? img.className : (img.getAttribute('class') || '');
        return /latex|formula|katex|math/i.test(cls) || img.hasAttribute('data-latex') || img.hasAttribute('data-formula');
    }

    // 从公式图片属性中获取公式文本
    function getFormulaText(img) {
        for (const attr of ['data-latex', 'data-formula', 'data-tex']) {
            const v = img.getAttribute(attr);
            if (v && v.trim()) return v.trim();
        }
        for (const attr of ['alt', 'title']) {
            const v = img.getAttribute(attr);
            if (v && /[\\^_{}$√±×÷≤≥≠≈∞∑∫π]/.test(v)) return v.trim();
        }
        return '';
    }

    // 清理表格 HTML：移除脚本/事件属性/内联样式，保留行列结构，统一加样式类
    function sanitizeTableHtml(tableEl) {
        const clone = tableEl.cloneNode(true);
        clone.querySelectorAll('script, style').forEach(n => n.remove());
        const all = [clone].concat(Array.from(clone.querySelectorAll('*')));
        all.forEach(el => {
            Array.from(el.attributes || []).forEach(attr => {
                const name = attr.name.toLowerCase();
                if (name.startsWith('on') || name === 'id' || name === 'contenteditable' || name === 'style' || name === 'width' || name === 'height') {
                    el.removeAttribute(attr.name);
                }
            });
        });
        clone.classList.add('qh-table');
        return clone.outerHTML || clone.innerHTML || '';
    }

    // 表格转纯文本（每行单元格用空格连接、行间换行）
    function tableToPlain(tableEl) {
        try {
            const rows = tableEl.querySelectorAll('tr');
            const lines = [];
            rows.forEach(tr => {
                const cells = Array.from(tr.querySelectorAll('th, td'))
                    .map(c => (c.textContent || '').replace(/\s+/g, ' ').trim())
                    .filter(Boolean);
                if (cells.length) lines.push(cells.join(' '));
            });
            return lines.join('\n');
        } catch(e) { return ''; }
    }

    // 将元素内容序列化为带图片/表格占位符的内联文本（保留图片、公式、表格在原文中的位置）
    // 返回 { text: '文字\u0001IMG0\u0001文字\u0001TBL0\u0001', images: [{src, alt, isFormula, formula}], tables: [{html, plain}] }
    function serializeInline(root) {
        const images = [];
        const tables = [];
        let out = '';
        function walk(node) {
            // 文本节点中的源码换行/缩进只是空白，按浏览器渲染规则折叠为单个空格
            // （真正的换行只来自 <br> 和块级元素边界，由下面逻辑插入 \n）
            if (node.nodeType === 3) { out += (node.nodeValue || '').replace(/\s+/g, ' '); return; }
            if (node.nodeType !== 1) return;
            const tag = node.tagName.toLowerCase();
            if (tag === 'script' || tag === 'style') return;
            if (tag === 'table') {
                tables.push({ html: sanitizeTableHtml(node), plain: tableToPlain(node) });
                out += `\n\u0001TBL${tables.length - 1}\u0001\n`;
                return;
            }
            if (tag === 'img') {
                const url = node.getAttribute('data-original') || node.src || '';
                if (!isUsableImageUrl(url)) return;
                const isFormula = isFormulaImage(node);
                images.push({ src: url, alt: node.alt || '', isFormula, formula: isFormula ? getFormulaText(node) : '' });
                out += `\u0001IMG${images.length - 1}\u0001`;
                return;
            }
            if (tag === 'br') { out += '\n'; return; }
            const isBlock = /^(div|p|li|tr|h[1-6]|section|article)$/.test(tag);
            const isCell = tag === 'td' || tag === 'th';
            if (isBlock) out += '\n';
            for (const child of node.childNodes) walk(child);
            if (isBlock) out += '\n';
            else if (isCell) out += ' ';
        }
        walk(root);
        const text = out
            .split('\n')
            .map(line => line.replace(/[ \t ]+/g, ' ').trim())
            .filter(Boolean)
            .join('\n');
        return { text, images, tables };
    }

    // 将内联文本中的图片/表格占位符替换为纯文本（公式文本、[公式N]/[图片N]、表格逐行文本）
    function inlineToPlain(text, images, tables) {
        if (!text) return '';
        let res = text.replace(/\u0001IMG(\d+)\u0001/g, (m, n) => {
            const img = images && images[Number(n)];
            if (img && img.formula) return ` ${img.formula} `;
            if (img && img.isFormula) return `[公式${Number(n) + 1}]`;
            return `[图片${Number(n) + 1}]`;
        }).replace(/\u0001TBL(\d+)\u0001/g, (m, n) => {
            const tb = tables && tables[Number(n)];
            return tb ? `\n${tb.plain}\n` : '';
        });
        return res.replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n').trim();
    }

    // 将内联文本渲染为 HTML，图片按原位置内联显示，表格还原为 <table>
    function inlineTextToHtml(text, images, opts = {}) {
        if (!text) return '';
        const { decode = false, fontClass = '', imgSrcMap = null, lineClass = null, tables = [] } = opts;
        const str = decode ? decodeText(text) : text;
        const tokenRe = /\u0001(?:IMG|TBL)\d+\u0001/g;
        return str.split('\n').map(line => {
            // 整行只有一张表格
            const onlyTbl = line.trim().match(/^\u0001TBL(\d+)\u0001$/);
            if (onlyTbl) {
                const tb = tables && tables[Number(onlyTbl[1])];
                return tb ? tb.html : '';
            }
            // 整行只有一张图片（如纯图片答案/整图解析）：按块级图片展示，不受行内公式的小尺寸限制
            const onlyImg = line.trim().match(/^\u0001IMG(\d+)\u0001$/);
            if (onlyImg) {
                const img = images && images[Number(onlyImg[1])];
                if (!img) return '';
                const src = imgSrcMap ? (imgSrcMap[img.src] || img.src) : img.src;
                const alt = (img.alt || '').replace(/"/g, '&quot;');
                return `<img class="block-img" src="${src}" alt="${alt}">`;
            }
            const tokens = line.split(/(\u0001(?:IMG|TBL)\d+\u0001)/g);
            const plainLine = line.replace(tokenRe, '').trim();
            const cls = lineClass ? lineClass(plainLine) : fontClass;
            let html = '';
            for (const tok of tokens) {
                if (!tok) continue;
                const tblMatch = tok.match(/^\u0001TBL(\d+)\u0001$/);
                if (tblMatch) {
                    const tb = tables && tables[Number(tblMatch[1])];
                    if (tb) html += tb.html;
                    continue;
                }
                const m = tok.match(/^\u0001IMG(\d+)\u0001$/);
                if (m) {
                    const img = images && images[Number(m[1])];
                    if (!img) continue;
                    const src = imgSrcMap ? (imgSrcMap[img.src] || img.src) : img.src;
                    const alt = (img.alt || '').replace(/"/g, '&quot;');
                    // 公式图片保持行内小尺寸；普通图片（截图/整图答案）按块级大图显示，可读
                    if (img.isFormula === false) {
                        html += `<img class="block-img" src="${src}" alt="${alt}">`;
                    } else {
                        html += `<img class="inline-img" src="${src}" alt="${alt}">`;
                    }
                } else {
                    html += cls ? `<span class="${cls}">${tok}</span>` : tok;
                }
            }
            return html;
        }).join('<br>');
    }

    // 将内联文本渲染为 Markdown（图片按原位置内联，表格输出 HTML 表格）
    function inlineToMarkdown(text, images, decode = false, tables = []) {
        if (!text) return '';
        const str = decode ? decodeText(text) : text;
        return str.replace(/\u0001IMG(\d+)\u0001/g, (m, n) => {
            const img = images && images[Number(n)];
            if (!img) return '';
            return `![](${img.src})`;
        }).replace(/\u0001TBL(\d+)\u0001/g, (m, n) => {
            const tb = tables && tables[Number(n)];
            return tb ? `\n\n${tb.html}\n\n` : '';
        });
    }

    // 合并多个内联文本，重新编号图片/表格占位符
    function joinInlineTexts(items, sep = '\n') {
        let text = '';
        const images = [];
        const tables = [];
        items.forEach((item, i) => {
            const offset = images.length;
            const tableOffset = tables.length;
            const shifted = item.text
                .replace(/\u0001IMG(\d+)\u0001/g, (m, n) => `\u0001IMG${Number(n) + offset}\u0001`)
                .replace(/\u0001TBL(\d+)\u0001/g, (m, n) => `\u0001TBL${Number(n) + tableOffset}\u0001`);
            if (i > 0 && text) text += sep;
            text += shifted;
            images.push(...(item.images || []));
            tables.push(...(item.tables || []));
        });
        return { text, images, tables };
    }

    function escapeRegExp(s) {
        return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    // 提取答案解析（兼容多种页面结构），返回内联文本（图片/表格保留原位置）
    function extractAnalysis(questionEl) {
        const result = { rawInline: '', textInline: '', rawText: '', text: '', images: [], tables: [] };
        if (!questionEl) return result;

        let contentEl = null;
        let labelEl = null;

        // 1) 新版结构：answerKeyBx / correctAnswerBx 等块，按标签文字匹配“解析”
        const blocks = questionEl.querySelectorAll('.answerKeyBx, .correctAnswerBx, .answerKeyBx2, .pn-txt, .pn-txt2, .pn-txt3, .answer-item, .answerItem, .answerBx');
        for (const block of blocks) {
            const lbl = block.querySelector('.answerFont, .pn-txt-title, .answer-title, .label, span');
            const lblText = lbl ? (lbl.textContent || '').replace(/\s+/g, '') : '';
            if (lblText.includes('解析')) {
                labelEl = lbl;
                contentEl = block.querySelector('.answerCon, .pn-val, .pn-val-list, .html-content-box, .answer-content') || block;
                break;
            }
        }

        // 2) 常见解析容器选择器
        if (!contentEl) {
            contentEl = questionEl.querySelector('.qtAnalysis, .analysisCon, .analysisBx, .analysis, .jieXi, .ansAnalysis, .answerAnalysis, .analysisContent, [class*="analysis"], [class*="Analysis"], [class*="jiexi"], [class*="jieXi"]');
        }

        // 3) 兜底：查找“答案解析”标签元素，取同级内容容器或父容器
        if (!contentEl) {
            const leaves = questionEl.querySelectorAll('span, div, p, b, strong, em, label, i');
            for (const node of leaves) {
                if (node.children.length > 0) continue;
                const t = (node.textContent || '').replace(/\s+/g, '');
                if (/^(答案)?解析[:：]?$/.test(t)) {
                    labelEl = node;
                    const sibling = node.nextElementSibling;
                    if (sibling && (sibling.textContent.trim() || sibling.querySelector('img, table'))) {
                        contentEl = sibling;
                    } else if (node.parentElement) {
                        contentEl = node.parentElement;
                    }
                    break;
                }
            }
        }

        if (!contentEl) return result;

        const inline = serializeInline(contentEl);
        let rawInline = inline.text;
        if (labelEl && contentEl.contains(labelEl)) {
            const labelText = (labelEl.textContent || '').replace(/\s+/g, '');
            rawInline = rawInline.replace(new RegExp('^\\s*' + escapeRegExp(labelText) + '\\s*'), '');
        }
        rawInline = rawInline.replace(/^\s*(?:答案)?解析\s*[:：]\s*/, '').trim();

        result.rawInline = rawInline;
        result.textInline = decodeText(rawInline);
        result.rawText = inlineToPlain(rawInline, inline.images, inline.tables);
        result.text = decodeText(result.rawText);
        result.images = inline.images;
        result.tables = inline.tables;
        return result;
    }

    // 提取正确答案（兼容多种页面结构，支持“答案为一整张图片”的简答题和表格答案），返回内联文本
    function extractAnswer(questionEl) {
        const result = { inlineRaw: '', inline: '', rawText: '', text: '', images: [], tables: [] };
        if (!questionEl) return result;

        let contentEl = null;
        let labelEl = null;

        // 1) 带“正确答案”标签的答案块（correctAnswerBx / answerKeyBx 等）
        const blocks = questionEl.querySelectorAll('.correctAnswerBx, .answerKeyBx, .answerKeyBx2, .pn-txt, .pn-txt2, .answer-item, .answerItem, .answerBx');
        for (const block of blocks) {
            const lbl = block.querySelector('.answerFont, .pn-txt-title, .answer-title, .label, span');
            const lblText = lbl ? (lbl.textContent || '').replace(/\s+/g, '') : '';
            if (lblText.includes('正确答案')) {
                labelEl = lbl;
                contentEl = block.querySelector('.answerCon, .pn-val, .pn-val-list, .html-content-box, .answer-content') || block;
                break;
            }
        }

        // 2) 常见答案容器
        if (!contentEl) {
            contentEl = questionEl.querySelector('.correctAnswerBx .answerCon, .correctAnswerBx .correctAnswer, .colorGreen, .mark_answer, .rightAnswerContent');
        }

        // 3) 兜底：按“正确答案”标签元素查找同级内容
        if (!contentEl) {
            const leaves = questionEl.querySelectorAll('span, div, p, b, strong, em, label, i');
            for (const node of leaves) {
                if (node.children.length > 0) continue;
                const t = (node.textContent || '').replace(/\s+/g, '');
                if (/^正确答案[:：]?$/.test(t)) {
                    labelEl = node;
                    const sibling = node.nextElementSibling;
                    if (sibling && (sibling.textContent.trim() || sibling.querySelector('img, table'))) {
                        contentEl = sibling;
                    } else if (node.parentElement) {
                        contentEl = node.parentElement;
                    }
                    break;
                }
            }
        }

        if (!contentEl) return result;

        const inline = serializeInline(contentEl);
        let rawInline = inline.text;
        if (labelEl && contentEl.contains(labelEl)) {
            const labelText = (labelEl.textContent || '').replace(/\s+/g, '');
            rawInline = rawInline.replace(new RegExp('^\\s*' + escapeRegExp(labelText) + '\\s*'), '');
        }
        rawInline = rawInline.replace(/^\s*正确答案\s*[:：]\s*/, '').trim();

        result.inlineRaw = rawInline;
        result.inline = decodeText(rawInline);
        result.rawText = inlineToPlain(rawInline, inline.images, inline.tables);
        result.text = decodeText(result.rawText);
        result.images = inline.images;
        result.tables = inline.tables;
        return result;
    }

    // UI 样式表
    GM_addStyle(`
        #menu-trigger {
            position: fixed; bottom: 30px; right: 30px; width: 60px; height: 60px;
            background: #fff; border: 2px solid #ff9a9e; border-radius: 50%;
            display: flex; align-items: center; justify-content: center;
            cursor: pointer; box-shadow: 0 8px 24px rgba(255,154,158,0.25); z-index: 10002;
            transition: all 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275);
        }
        #menu-trigger:hover { transform: scale(1.15) rotate(10deg); }
        #menu-trigger:active { transform: scale(0.9); }
        #menu-trigger .icon { font-size: 28px; }

        #export-panel {
            position: fixed; bottom: 105px; right: 30px; width: 280px;
            background: #fff; border-radius: 26px; box-shadow: 0 20px 60px rgba(0,0,0,0.12);
            z-index: 10001; padding: 24px; display: none; border: 1px solid #fdf2f2;
            transform-origin: bottom right; overflow: hidden;
        }
        .panel-show { display: block !important; animation: dropletIn 0.5s cubic-bezier(0.175, 0.885, 0.32, 1.275) forwards; }

        @keyframes dropletIn {
            0% { transform: scale(0.3) translateY(60px); opacity: 0; }
            100% { transform: scale(1) translateY(0); opacity: 1; }
        }

        .btn-stack button {
            position: relative; overflow: hidden;
            width: 100%; padding: 12px; border-radius: 14px; cursor: pointer;
            font-size: 13px; border: 1.5px solid #ffe4e6; background: transparent;
            color: #ff9a9e; font-weight: 500;
            transition: all 0.3s cubic-bezier(0.25, 0.46, 0.45, 0.94);
        }
        .btn-stack button:hover:not(:disabled) {
            transform: translateY(-2px) scale(1.04);
            box-shadow: 0 5px 15px rgba(0,0,0,0.08);
        }
        .btn-stack button:active:not(:disabled) { transform: scale(0.96); }

        @keyframes flow { 0% { background-position: 0% 50%; } 100% { background-position: 100% 50%; } }

        .word-btn:hover:not(:disabled) { background: linear-gradient(90deg, #2b579a, #4a90e2, #2b579a) !important; background-size: 200% !important; animation: flow 2s infinite linear !important; color: white !important; border-color: transparent !important; }
        .pdf-btn:hover:not(:disabled) { background: linear-gradient(90deg, #f56c6c, #ff9a9e, #f56c6c) !important; background-size: 200% !important; animation: flow 2s infinite linear !important; color: white !important; border-color: transparent !important; }
        .xlsx-btn:hover:not(:disabled) { background: linear-gradient(90deg, #217346, #34a853, #217346) !important; background-size: 200% !important; animation: flow 2s infinite linear !important; color: white !important; border-color: transparent !important; }
        .md-btn:hover:not(:disabled) { background: linear-gradient(90deg, #444, #888, #444) !important; background-size: 200% !important; animation: flow 2s infinite linear !important; color: white !important; border-color: transparent !important; }

        .highlight-red { background: linear-gradient(135deg, #ff9a9e, #fecfef) !important; color: white !important; border: none !important; }
        .success-green {
            background: #f0fdf4 !important;
            color: #22c55e !important;
            border-color: #22c55e !important;
            font-weight: bold;
        }

        .ripple {
            position: absolute; background: rgba(255, 255, 255, 0.5);
            border-radius: 50%; transform: scale(0); animation: rippleEffect 0.6s ease-out;
            pointer-events: none;
        }
        @keyframes rippleEffect { to { transform: scale(4); opacity: 0; } }

        #log-area {
            background: #fdf2f2; border-radius: 12px; padding: 10px; font-size: 11px;
            color: #ff9a9e; margin-bottom: 15px; font-family: monospace;
            max-height: 60px; overflow-y: auto; border: 1px solid #ffe4e6;
        }
        .btn-stack { display: flex; flex-direction: column; gap: 10px; }
        button:disabled { opacity: 0.3 !important; cursor: not-allowed !important; filter: grayscale(1); transform: none !important; }

        #pdf-render-area { position: fixed; left: -9999px; top: 0; width: 800px; background: #fff; padding: 50px; }

        .mode-badge {
            display: inline-block; padding: 2px 8px; border-radius: 10px;
            font-size: 10px; font-weight: bold; margin-left: 5px;
        }
        .mode-quiz { background: #ede9fe; color: #7c3aed; }
        .mode-homework { background: #fef3c7; color: #d97706; }
        .mode-inclass { background: #dbeafe; color: #2563eb; }
    `);

    function createRipple(event) {
        const btn = event.currentTarget;
        const circle = document.createElement("span");
        const diameter = Math.max(btn.clientWidth, btn.clientHeight);
        const radius = diameter / 2;
        const rect = btn.getBoundingClientRect();
        circle.style.width = circle.style.height = `${diameter}px`;
        circle.style.left = `${event.clientX - rect.left - radius}px`;
        circle.style.top = `${event.clientY - rect.top - radius}px`;
        circle.classList.add("ripple");
        const oldRipple = btn.getElementsByClassName("ripple")[0];
        if (oldRipple) oldRipple.remove();
        btn.appendChild(circle);
    }

    function addLog(msg) {
        const logArea = document.getElementById('log-area');
        const line = document.createElement('div');
        line.innerText = `> ${msg}`;
        logArea.appendChild(line);
        logArea.scrollTop = logArea.scrollHeight;
    }

    // 解析连线题答案为结构化配对
    function parseMatchingAnswer(ans) {
        if (!ans) return null;
        const lines = ans.replace(/正确答案[：:]\s*/g, '').split('\n').map(s => s.trim()).filter(Boolean);
        if (lines.length < 2 || lines.length % 2 !== 0) return null;
        const pairs = [];
        for (let i = 0; i < lines.length; i += 2) {
            pairs.push({ left: lines[i], right: lines[i + 1] });
        }
        return pairs.length > 0 ? pairs : null;
    }

    // 作业页面解析逻辑（原有功能）
    function parseHomeworkPage(e) {
        createRipple(e);
        parsedData = [];
        const pBtn = document.getElementById('p-btn');
        const eBtns = document.querySelectorAll('.e-btn');

        addLog("正在提取页面题目...");
        pBtn.innerText = "正在解析...";
        pBtn.disabled = true;

        const keepAns = document.getElementById('c-ans').checked;
        const keepAnalysis = document.getElementById('c-analysis').checked;
        const items = document.querySelectorAll('.questionLi');

        if (items.length === 0) {
            addLog("未找到题目，请确认在作业查看页！");
            pBtn.disabled = false;
            pBtn.innerText = "1. 解析本页题目";
            return;
        }

        items.forEach((el, i) => {
            const type = el.querySelector('.colorShallow')?.innerText.replace(/[()（）]/g, '') || '题型';
            const qtContent = el.querySelector('.qtContent');
            const titleContainer = qtContent || el.querySelector('.mark_name');

            // 题目内容（内联图片/公式保留在原位置）
            const titleInlineData = serializeInline(titleContainer);
            const titleImages = titleInlineData.images;
            const titleTables = titleInlineData.tables || [];
            let titleInlineRaw = titleInlineData.text.replace(/\((?:\s*)\)|（(?:\s*)）/g, '(    )');
            let title = inlineToPlain(titleInlineRaw, titleImages, titleTables) || titleContainer?.innerText.trim() || '';
            if (!titleInlineRaw) titleInlineRaw = title;

            let options = [];
            const optionInlines = [];
            const optionImages = [];
            el.querySelectorAll('.mark_letter li').forEach(li => {
                const inl = serializeInline(li);
                if (inl.text) {
                    options.push(inlineToPlain(inl.text, inl.images, inl.tables));
                    optionInlines.push({ raw: inl.text, text: decodeText(inl.text), images: inl.images, tables: inl.tables });
                    optionImages.push(...inl.images);
                }
            });

            let ans = '', answerInlineRaw = '', answerInlineImages = [], answerInlineTables = [];
            if (keepAns) {
                const ansEls = el.querySelectorAll('.rightAnswerContent');
                if (ansEls.length > 0) {
                    ans = [...ansEls].map(e => e.innerText.trim()).filter(Boolean).join('\n');
                    const joined = joinInlineTexts([...ansEls].map(e => serializeInline(e)));
                    answerInlineRaw = joined.text;
                    answerInlineImages = joined.images;
                    answerInlineTables = joined.tables || [];
                } else {
                    const colorGreen = el.querySelector('.colorGreen');
                    if (colorGreen) {
                        ans = colorGreen.innerText.replace('正确答案:', '').trim();
                        const inl = serializeInline(colorGreen);
                        answerInlineRaw = inl.text.replace(/^正确答案[:：]\s*/, '');
                        answerInlineImages = inl.images;
                        answerInlineTables = inl.tables || [];
                    }
                }
                if (!ans) ans = '未记录';
            }

            // ===== 连线题：提取配对项 =====
            let matchingGroups = null;
            if (type.includes('连线')) {
                const matchingDls = el.querySelectorAll('.mark_matching');
                if (matchingDls.length >= 2) {
                    const cleanDd = dd => dd.innerText.replace(/\s+/g, ' ').trim();
                    const group1 = [...matchingDls[0].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                    const group2 = [...matchingDls[1].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                    matchingGroups = { group1, group2 };
                }
            }

            // ===== 阅读理解：提取子题 =====
            if (type.includes('阅读理解')) {
                const subItems = el.querySelectorAll('.mark_read .mark_item');
                if (subItems.length > 0) {
                    const subParts = [];
                    subItems.forEach((item, si) => {
                        const subName = item.querySelector('.mark_name');
                        const subType = subName?.querySelector('.colorShallow')?.innerText?.replace(/[()（）]/g, '') || '单选题';
                        const subTitle = subName?.innerText?.replace(/^\(\d+\)\s*/, '').replace(/\(\d+\)\s*/, '').trim() || '';
                        const subOpts = [];
                        item.querySelectorAll('.mark_letter li').forEach(li => subOpts.push(li.innerText.trim()));
                        let subAns = '';
                        if (keepAns) {
                            const subColorGreen = item.querySelector('.colorGreen');
                            if (subColorGreen) subAns = subColorGreen.innerText.replace('正确答案:', '').trim();
                        }
                        subParts.push(`(${si + 1}) [${subType}] ${subTitle}` + (subOpts.length ? '\n' + subOpts.join('\n') : '') + (subAns ? `\n答案：${subAns}` : ''));
                    });
                    title += '\n' + subParts.join('\n');
                    titleInlineRaw = ''; // 阅读理解子题按纯文本处理（走旧文本渲染）
                    options = []; // 清空父题选项，避免重复
                    optionInlines.length = 0;
                    ans = ''; // 答案已在子题中，清空父题答案
                    answerInlineRaw = '';
                    answerInlineImages = [];
                    answerInlineTables = [];
                }
            }

            // 提取答案中的图片
            const ansImages = keepAns ? extractImages(el.querySelector('.colorGreen') || el.querySelector('.mark_answer')) : [];
            // 提取答案解析
            const ana = keepAnalysis ? extractAnalysis(el) : { rawInline: '', textInline: '', rawText: '', text: '', images: [], tables: [] };
            // 连线题答案：解析为结构化配对
            const matchingAnswer = (keepAns && type.includes('连线')) ? parseMatchingAnswer(ans) : null;
            parsedData.push({
                id: i + 1, type, title,
                titleInline: titleInlineRaw, titleInlineRaw, titleTables,
                options, optionInlines,
                answer: ans, answerInline: answerInlineRaw, answerInlineRaw, answerInlineImages, answerInlineTables,
                analysis: ana.text, analysisInline: ana.textInline, analysisInlineRaw: ana.rawInline,
                rawAnalysis: ana.rawText, analysisImages: ana.images, analysisTables: ana.tables || [],
                rawTitle: title, rawOptions: [...options],
                titleImages, optionImages, ansImages,
                matchingGroups, matchingAnswer
            });
        });

        setTimeout(() => {
            addLog(`提取完毕！共 ${parsedData.length} 道题目`);
            pBtn.disabled = false;
            pBtn.innerText = "✅ 解析成功";
            pBtn.classList.remove('highlight-red');
            pBtn.classList.add('success-green');
            eBtns.forEach(b => b.disabled = false);
        }, 500);
    }

    // 章节测验页面解析逻辑（新功能）
    function parseQuizPage(e) {
        createRipple(e);
        parsedData = [];
        const pBtn = document.getElementById('p-btn');
        const eBtns = document.querySelectorAll('.e-btn');

        addLog("正在从章节测验提取题目...");
        pBtn.innerText = "正在解析...";
        pBtn.disabled = true;

        const keepAns = document.getElementById('c-ans').checked;

        // 检查字体覆盖率
        initFontMapping();
        doParseQuiz(e);
    }

    function doParseQuiz(e) {
        parsedData = [];
        const pBtn = document.getElementById('p-btn');
        const eBtns = document.querySelectorAll('.e-btn');
        const keepAns = document.getElementById('c-ans').checked;

        // 递归查找测验所在的 iframe
        function findQuizFrameRecursive(doc, depth) {
            if (depth > 5) return null;

            // 检查当前文档是否包含题目
            if (doc.querySelector('.TiMu')) {
                return doc;
            }

            // 递归搜索所有 iframe
            const iframes = doc.querySelectorAll('iframe');
            for (const iframe of iframes) {
                try {
                    const innerDoc = iframe.contentDocument || iframe.contentWindow.document;
                    if (!innerDoc) continue;

                    // 检查当前 iframe
                    if (innerDoc.querySelector('.TiMu')) {
                        return innerDoc;
                    }

                    // 递归搜索更深层的 iframe
                    const result = findQuizFrameRecursive(innerDoc, depth + 1);
                    if (result) return result;
                } catch(err) {
                    // 跨域 iframe，跳过
                    continue;
                }
            }
            return null;
        }

        function findQuizFrame() {
            // 先尝试直接通过 frame name 查找
            try {
                const frame = window.frames['frame_content'];
                if (frame) {
                    const doc = frame.document;
                    if (doc && doc.querySelector('.TiMu')) {
                        return doc;
                    }
                }
            } catch(e) {}

            // 递归搜索所有 iframe
            return findQuizFrameRecursive(document, 0);
        }

        // 等待 iframe 加载后再查找
        setTimeout(() => {
            const quizDoc = findQuizFrame();

            if (!quizDoc) {
                addLog("未找到测验，请确认已进入测验页面！");
                addLog("提示：请点击章节中的测验链接进入");
                pBtn.disabled = false;
                pBtn.innerText = "1. 解析测验题目";
                return;
            }

            parseQuizContent(quizDoc, keepAns, pBtn, eBtns);
        }, 500);
    }

    function parseQuizContent(quizDoc, keepAns, pBtn, eBtns) {
        const questions = quizDoc.querySelectorAll('.TiMu');
        const keepAnalysis = document.getElementById('c-analysis').checked;

        if (questions.length === 0) {
            addLog("未找到题目，请确认页面已加载完成！");
            pBtn.disabled = false;
            pBtn.innerText = "1. 解析测验题目";
            return;
        }

        questions.forEach((el, i) => {
            const numEl = el.querySelector('.Zy_TItle i');
            const num = numEl ? numEl.innerText.trim() : String(i + 1);

            const typeEl = el.querySelector('.newZy_TItle');
            let type = typeEl ? typeEl.innerText.replace(/[【】]/g, '').trim() : '';

            // 如果没有明确的题型标签，根据 DOM 结构自动推断
            if (!type) {
                const hasOptions = el.querySelector('.Zy_ulTop li');
                const answerEl = el.querySelector('.correctAnswerBx .answerCon');
                const answerText = answerEl ? answerEl.innerText.trim() : '';

                if (hasOptions) {
                    // 有选项：判断是单选还是多选
                    if (answerText.length <= 1) {
                        type = '单选题';
                    } else {
                        type = '多选题';
                    }
                } else if (answerText === '对' || answerText === '错') {
                    type = '判断题';
                } else if (el.querySelector('.correctAnswerBx .correctAnswer span[style]') ||
                           el.querySelector('.correctAnswerBx .correctAnswer')) {
                    type = '简答题';
                } else {
                    type = '未知题型';
                }
            }

            const titleEl = el.querySelector('.font-cxsecret, .fontLabel');
            const typeText = typeEl ? typeEl.innerText : '';
            let rawTitle = '', title = '';
            if (titleEl) {
                rawTitle = titleEl.innerText.replace(typeText, '').trim();
            }
            title = decodeText(rawTitle);
            title = title.replace(/\((?:\s*)\)|（(?:\s*)）/g, '(    )');

            // 题目内容（内联图片/公式保留在原位置）
            const titleContainer = titleEl || el.querySelector('.Zy_TItle, .Zy_TItile');
            const titleInlineData = serializeInline(titleContainer);
            let titleInlineRaw = titleInlineData.text;
            if (typeText) titleInlineRaw = titleInlineRaw.replace(typeText.trim(), '').trim();
            if (!titleInlineRaw) titleInlineRaw = rawTitle;
            titleInlineRaw = titleInlineRaw.replace(/\((?:\s*)\)|（(?:\s*)）/g, '(    )');
            const titleInline = decodeText(titleInlineRaw);
            const titleImages = titleInlineData.images;
            const titleTables = titleInlineData.tables || [];
            if (!title) title = decodeText(inlineToPlain(titleInlineRaw, titleImages, titleTables));

            const options = [], rawOptions = [], optionInlines = [], optionImages = [];
            el.querySelectorAll('.Zy_ulTop li').forEach(li => {
                const inl = serializeInline(li);
                if (inl.text) {
                    rawOptions.push(inl.text);
                    options.push(decodeText(inlineToPlain(inl.text, inl.images, inl.tables)));
                    optionInlines.push({ raw: inl.text, text: decodeText(inl.text), images: inl.images, tables: inl.tables });
                    optionImages.push(...inl.images);
                }
            });

            // 提取答案解析（先于答案提取不影响 DOM）
            const ana = keepAnalysis ? extractAnalysis(el) : { rawInline: '', textInline: '', rawText: '', text: '', images: [], tables: [] };

            // 提取正确答案（支持纯图片答案）
            const ansInfo = keepAns ? extractAnswer(el) : { inlineRaw: '', inline: '', rawText: '', text: '', images: [], tables: [] };
            let ans = ansInfo.text;
            let answerInlineRaw = ansInfo.inlineRaw;
            let answerInline = ansInfo.inline;
            let answerInlineImages = ansInfo.images;
            let answerInlineTables = ansInfo.tables || [];
            // 兜底：答案容器内若有未被内联收录的图片，一并保留
            const ansContainer = el.querySelector('.correctAnswerBx, .answerKeyBx');
            const ansImages = keepAns ? extractImages(ansContainer) : [];
            if (keepAns && !answerInlineImages.length && ansImages.length) {
                answerInlineImages = ansImages;
                if (!answerInlineRaw) {
                    answerInlineRaw = ansImages.map((img, idx) => `\u0001IMG${idx}\u0001`).join('\n');
                    answerInline = answerInlineRaw;
                }
            }
            if (!ans && (answerInlineImages.length || answerInlineTables.length)) ans = inlineToPlain(answerInlineRaw, answerInlineImages, answerInlineTables);

            // ===== 连线题：提取配对项 =====
            let matchingGroups = null;
            if (type.includes('连线')) {
                const matchingDls = el.querySelectorAll('.mark_matching');
                if (matchingDls.length >= 2) {
                    const cleanDd = dd => dd.innerText.replace(/\s+/g, ' ').trim();
                    const group1 = [...matchingDls[0].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                    const group2 = [...matchingDls[1].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                    matchingGroups = { group1, group2 };
                }
            }

            if (title || options.length > 0) {
                const matchingAnswer = (keepAns && type.includes('连线')) ? parseMatchingAnswer(ans) : null;
                parsedData.push({
                    id: parseInt(num) || (i + 1),
                    type: type,
                    title: title,
                    titleInline: titleInline,
                    titleInlineRaw: titleInlineRaw,
                    titleTables: titleTables,
                    options: options,
                    optionInlines: optionInlines,
                    answer: ans,
                    answerInline: answerInline,
                    answerInlineRaw: answerInlineRaw,
                    answerInlineImages: answerInlineImages,
                    answerInlineTables: answerInlineTables,
                    analysis: ana.text,
                    analysisInline: ana.textInline,
                    analysisInlineRaw: ana.rawInline,
                    rawAnalysis: ana.rawText,
                    analysisImages: ana.images,
                    analysisTables: ana.tables || [],
                    rawTitle: rawTitle,
                    rawOptions: rawOptions,
                    titleImages,
                    optionImages,
                    ansImages,
                    matchingGroups,
                    matchingAnswer,
                });
            }
        });

        setTimeout(() => {
            if (parsedData.length > 0) {
                addLog(`提取完毕！共 ${parsedData.length} 道题目`);
                pBtn.disabled = false;
                pBtn.innerText = "✅ 解析成功";
                pBtn.classList.remove('highlight-red');
                pBtn.classList.add('success-green');
                eBtns.forEach(b => b.disabled = false);
            } else {
                addLog("未能提取到题目，请检查页面结构！");
                pBtn.disabled = false;
                pBtn.innerText = "1. 解析测验题目";
            }
        }, 500);
    }

    // 随堂练习页面解析逻辑
    function parseInClassExercise(e) {
        createRipple(e);
        parsedData = [];
        const pBtn = document.getElementById('p-btn');
        const eBtns = document.querySelectorAll('.e-btn');

        addLog("正在从随堂练习提取题目...");
        pBtn.innerText = "正在解析...";
        pBtn.disabled = true;

        const keepAns = document.getElementById('c-ans').checked;
        const keepAnalysis = document.getElementById('c-analysis').checked;

        // 递归查找随堂练习所在的 iframe
        function findInClassFrameRecursive(doc, depth) {
            if (depth > 5) return null;

            // 支持两种页面结构：.question-item 和 .top-question
            if (doc.querySelector('.question-item') || doc.querySelector('.top-question')) {
                return doc;
            }

            const iframes = doc.querySelectorAll('iframe');
            for (const iframe of iframes) {
                try {
                    const innerDoc = iframe.contentDocument || iframe.contentWindow.document;
                    if (!innerDoc) continue;
                    if (innerDoc.querySelector('.question-item') || innerDoc.querySelector('.top-question')) {
                        return innerDoc;
                    }
                    const result = findInClassFrameRecursive(innerDoc, depth + 1);
                    if (result) return result;
                } catch(err) {
                    continue;
                }
            }
            return null;
        }

        setTimeout(() => {
            // 先尝试通过 frame name 查找
            let inClassDoc = null;
            try {
                const frame = window.frames['frame_content-hd'];
                if (frame) {
                    const doc = frame.document;
                    if (doc && (doc.querySelector('.question-item') || doc.querySelector('.top-question'))) {
                        inClassDoc = doc;
                    }
                }
            } catch(e) {}

            if (!inClassDoc) {
                inClassDoc = findInClassFrameRecursive(document, 0);
            }

            if (!inClassDoc) {
                addLog("未找到随堂练习题目，请确认已进入练习页面！");
                pBtn.disabled = false;
                pBtn.innerText = "1. 解析随堂练习";
                return;
            }

            // 检测页面结构类型
            const useNewStructure = inClassDoc.querySelector('.top-question') && !inClassDoc.querySelector('.question-item');
            const questions = useNewStructure
                ? inClassDoc.querySelectorAll('.top-question')
                : inClassDoc.querySelectorAll('.question-item');

            if (questions.length === 0) {
                addLog("未找到题目，请确认页面已加载完成！");
                pBtn.disabled = false;
                pBtn.innerText = "1. 解析随堂练习";
                return;
            }

            addLog(`检测到${useNewStructure ? '新版' : '旧版'}页面结构，共 ${questions.length} 道题`);

            questions.forEach((el, i) => {
                let num = String(i + 1);
                let type = '';
                let title = '';
                const options = [];
                const titleImages = [];
                const titleTables = [];
                const optionImages = [];
                const optionInlines = [];
                let ansImages = [];
                let ans = '';
                let ansContainer = null;
                let titleInlineRaw = '';
                let answerInlineRaw = '';
                let answerInlineImages = [];
                let answerInlineTables = [];

                if (useNewStructure) {
                    // 新版结构：.top-question
                    const leftTitle = el.querySelector('.left-title');
                    if (leftTitle) {
                        // 提取题号
                        const numMatch = leftTitle.innerText.match(/^(\d+)/);
                        if (numMatch) num = numMatch[1];

                        // 提取题型
                        const typeEl = leftTitle.querySelector('.question-type');
                        if (typeEl) {
                            type = typeEl.innerText.replace(/[[\]]/g, '').trim();
                        }

                        // 提取题目内容
                        const titleBox = leftTitle.querySelector('.html-content-box');
                        if (titleBox) {
                            const inl = serializeInline(titleBox);
                            titleInlineRaw = inl.text;
                            title = inlineToPlain(inl.text, inl.images, inl.tables);
                            titleImages.push(...inl.images);
                            titleTables.push(...inl.tables);
                        }
                    }

                    // 新版结构中，答案在下一个兄弟元素 .person-answer 中
                    ansContainer = el.nextElementSibling;
                    if (ansContainer && ansContainer.classList.contains('person-answer')) {
                        // 提取"正确答案"（优先）或"我的答案"
                        if (keepAns) {
                            // 优先提取"正确答案"（.pn-txt2 .pn-val）
                            const correctAnsVal = ansContainer.querySelector('.pn-txt2 .pn-val');
                            const ansValEl = correctAnsVal || ansContainer.querySelector('.pn-val');
                            if (ansValEl) {
                                ans = ansValEl.innerText.trim();
                                const inl = serializeInline(ansValEl);
                                answerInlineRaw = inl.text;
                                answerInlineImages = inl.images;
                                answerInlineTables = inl.tables;
                            }
                        }
                        // 提取答案图片
                        if (keepAns) {
                            ansImages = extractImages(ansContainer);
                        }
                    }

                    // 新版结构中，选项在 .static-box 下的 .chose-item 中
                    const staticBox = el.parentElement.querySelector('.static-box');
                    if (staticBox) {
                        staticBox.querySelectorAll('.chose-item').forEach(item => {
                            const txt = item.querySelector('.chose-txt');
                            const srcEl = txt || item;
                            const inl = serializeInline(srcEl);
                            if (inl.text) {
                                const plain = inlineToPlain(inl.text, inl.images, inl.tables);
                                options.push(decodeText(plain));
                                optionInlines.push({ raw: inl.text, text: decodeText(inl.text), images: inl.images, tables: inl.tables });
                                optionImages.push(...inl.images);
                            }
                            // 选项图片在 .chose-txt 之外时补充
                            const extraImgs = extractImages(item).filter(img => !inl.images.some(i2 => i2.src === img.src));
                            if (extraImgs.length) {
                                const offset = inl.images.length;
                                optionImages.push(...extraImgs);
                                if (inl.text) {
                                    const last = optionInlines[optionInlines.length - 1];
                                    extraImgs.forEach((img, idx) => {
                                        last.raw += `\u0001IMG${offset + idx}\u0001`;
                                        last.text += `\u0001IMG${offset + idx}\u0001`;
                                        last.images.push(img);
                                    });
                                }
                            }
                        });
                    }
                } else {
                    // 旧版结构：.question-item
                    const nameEl = el.querySelector('.question-name');
                    if (nameEl) {
                        const numMatch = nameEl.innerText.match(/^(\d+)/);
                        if (numMatch) num = numMatch[1];
                        const greyText = nameEl.querySelector('.grey-text');
                        if (greyText) {
                            type = greyText.innerText.replace(/[[\]]/g, '').trim();
                        }
                    }

                    const titleBox = el.querySelector('.html-content-box');
                    if (titleBox) {
                        const inl = serializeInline(titleBox);
                        titleInlineRaw = inl.text;
                        title = inlineToPlain(inl.text, inl.images, inl.tables);
                        titleImages.push(...inl.images);
                        titleTables.push(...inl.tables);
                    }

                    el.querySelectorAll('.answer-list li').forEach(li => {
                        const inl = serializeInline(li);
                        if (inl.text) {
                            const plain = inlineToPlain(inl.text, inl.images, inl.tables);
                            options.push(decodeText(plain));
                            optionInlines.push({ raw: inl.text, text: decodeText(inl.text), images: inl.images, tables: inl.tables });
                            optionImages.push(...inl.images);
                        }
                    });

                    if (keepAns) {
                        const personAnswer = el.querySelector('.person-answer');
                        if (personAnswer) {
                            // 优先提取"正确答案"（.pn-txt2）
                            const correctAnswerBlock = personAnswer.querySelector('.pn-txt2');
                            if (correctAnswerBlock) {
                                // 填空题：正确答案在 .pn-val-list .pn-val-item 中
                                const valList = correctAnswerBlock.querySelector('.pn-val-list');
                                if (valList) {
                                    const items = valList.querySelectorAll('.pn-val-item');
                                    const ansParts = [];
                                    const inlineParts = [];
                                    items.forEach((item, idx) => {
                                        const valBox = item.querySelector('.html-content-box');
                                        const srcEl = valBox || item;
                                        const valText = srcEl.innerText.trim();
                                        ansParts.push(`(${idx + 1}) ${valText}`);
                                        const inl = serializeInline(srcEl);
                                        inlineParts.push({ text: `(${idx + 1}) ` + inl.text, images: inl.images, tables: inl.tables });
                                    });
                                    ans = ansParts.join('\n');
                                    const joined = joinInlineTexts(inlineParts);
                                    answerInlineRaw = joined.text;
                                    answerInlineImages = joined.images;
                                    answerInlineTables = joined.tables || [];
                                } else {
                                    // 选择题/判断题：正确答案在 .pn-val 中
                                    const ansVal = correctAnswerBlock.querySelector('.pn-val');
                                    if (ansVal) {
                                        ans = ansVal.innerText.trim();
                                        const inl = serializeInline(ansVal);
                                        answerInlineRaw = inl.text;
                                        answerInlineImages = inl.images;
                                        answerInlineTables = inl.tables;
                                    }
                                }
                            } else {
                                // 兼容旧版：如果没有 .pn-txt2，尝试提取第一个 .pn-val
                                const ansVal = personAnswer.querySelector('.pn-val');
                                if (ansVal) {
                                    ans = ansVal.innerText.trim();
                                    const inl = serializeInline(ansVal);
                                    answerInlineRaw = inl.text;
                                    answerInlineImages = inl.images;
                                    answerInlineTables = inl.tables;
                                }
                            }
                            optionImages.push(...extractImages(personAnswer));
                        }
                    }
                }

                titleInlineRaw = titleInlineRaw.replace(/\((?:\s*)\)|（(?:\s*)）/g, '(    )');
                const titleInline = decodeText(titleInlineRaw);
                title = decodeText(inlineToPlain(titleInlineRaw, titleImages, titleTables) || title);
                title = title.replace(/\((?:\s*)\)|（(?:\s*)）/g, '(    )');

                // 如果没有明确题型，自动推断
                if (!type) {
                    if (options.length > 0) {
                        type = '单选题';
                    } else if (title.includes('对') || title.includes('错')) {
                        type = '判断题';
                    } else {
                        type = '简答题';
                    }
                }

                // ===== 答案解析 =====
                let ana = { rawInline: '', textInline: '', rawText: '', text: '', images: [], tables: [] };
                if (keepAnalysis) {
                    ana = extractAnalysis(el);
                    if (!ana.text && ana.images.length === 0 && (!ana.tables || ana.tables.length === 0) && useNewStructure && ansContainer) {
                        ana = extractAnalysis(ansContainer);
                    }
                }

                // ===== 连线题：提取配对项 =====
                let matchingGroups = null;
                if (type.includes('连线')) {
                    const matchingDls = el.querySelectorAll('.mark_matching');
                    if (matchingDls.length >= 2) {
                        const cleanDd = dd => dd.innerText.replace(/\s+/g, ' ').trim();
                        const group1 = [...matchingDls[0].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                        const group2 = [...matchingDls[1].querySelectorAll('dd')].map(cleanDd).filter(Boolean);
                        matchingGroups = { group1, group2 };
                    }
                }

                if (title || options.length > 0) {
                    const matchingAnswer = (keepAns && type.includes('连线')) ? parseMatchingAnswer(ans) : null;
                    const answerInline = decodeText(answerInlineRaw);
                    parsedData.push({
                        id: parseInt(num) || (i + 1),
                        type: type,
                        title: title,
                        titleInline: titleInline,
                        titleInlineRaw: titleInlineRaw,
                        titleTables: titleTables,
                        options: options,
                        optionInlines: optionInlines,
                        answer: ans,
                        answerInline: answerInline,
                        answerInlineRaw: answerInlineRaw,
                        answerInlineImages: answerInlineImages,
                        answerInlineTables: answerInlineTables,
                        analysis: ana.text,
                        analysisInline: ana.textInline,
                        analysisInlineRaw: ana.rawInline,
                        rawAnalysis: ana.rawText,
                        analysisImages: ana.images,
                        analysisTables: ana.tables || [],
                        rawTitle: title,
                        rawOptions: [...options],
                        titleImages,
                        optionImages,
                        ansImages,
                        matchingGroups,
                        matchingAnswer,
                    });
                }
            });

            setTimeout(() => {
                if (parsedData.length > 0) {
                    addLog(`提取完毕！共 ${parsedData.length} 道题目`);
                    pBtn.disabled = false;
                    pBtn.innerText = "✅ 解析成功";
                    pBtn.classList.remove('highlight-red');
                    pBtn.classList.add('success-green');
                    eBtns.forEach(b => b.disabled = false);
                } else {
                    addLog("未能提取到题目，请检查页面结构！");
                    pBtn.disabled = false;
                    pBtn.innerText = "1. 解析随堂练习";
                }
            }, 500);
        }, 500);
    }

    function parsePage(e) {
        if (pageMode === 'quiz') {
            parseQuizPage(e);
        } else if (pageMode === 'inclass') {
            parseInClassExercise(e);
        } else {
            parseHomeworkPage(e);
        }
    }

    // 构建 UI
    const trigger = document.createElement('div');
    trigger.id = 'menu-trigger';
    trigger.innerHTML = '<span class="icon">🐱</span>';
    document.body.appendChild(trigger);

    const panel = document.createElement('div');
    panel.id = 'export-panel';

    const modeLabel = pageMode === 'quiz'
        ? '<span class="mode-badge mode-quiz">章节测验</span>'
        : pageMode === 'inclass'
        ? '<span class="mode-badge mode-inclass">随堂练习</span>'
        : '<span class="mode-badge mode-homework">作业</span>';

    const titleText = pageMode === 'quiz'
        ? '学习通章节测验导出助手'
        : pageMode === 'inclass'
        ? '学习通随堂练习导出助手'
        : '学习通作业导出助手';

    const quizBtns = pageMode === 'quiz'
        ? '<button class="e-btn html-btn" data-type="html" disabled>导出 HTML（内嵌字体）</button><button class="e-btn pdf-btn" data-type="pdf" disabled>导出 PDF</button>'
        : '<button class="e-btn word-btn" data-type="docx" disabled>导出 Word (.docx)</button><button class="e-btn xlsx-btn" data-type="xlsx" disabled>导出 Excel (.xlsx)</button><button class="e-btn pdf-btn" data-type="pdf" disabled>导出 PDF (.pdf)</button><button class="e-btn md-btn" data-type="copy-md" disabled>复制 Markdown</button>';

    panel.innerHTML = `
        <h3 style="text-align:center;margin:0 0 10px 0;color:#666;font-size:15px">${titleText} ${modeLabel}</h3>
        <div id="log-area">等待指令...</div>
        <div style="text-align:center;margin-bottom:12px;font-size:12px;color:#888">
            <input type="checkbox" id="c-ans" checked> <label for="c-ans" style="cursor:pointer">包含答案</label>
            <span style="margin:0 8px;color:#e5e7eb">|</span>
            <input type="checkbox" id="c-analysis" checked> <label for="c-analysis" style="cursor:pointer">包含解析</label>
        </div>
        <div class="btn-stack">
            <button id="p-btn" class="highlight-red">${pageMode === 'quiz' ? '1. 解析测验题目' : pageMode === 'inclass' ? '1. 解析随堂练习' : '1. 解析本页题目'}</button>
            ${quizBtns}
            <button id="goto-top" style="border:none;background:none;color:#ccc;font-size:11px;margin-top:5px;cursor:pointer">回到顶部 ↑</button>
        </div>
        <div id="pdf-render-area"></div>
    `;
    document.body.appendChild(panel);

    trigger.onclick = () => {
        const isShow = panel.classList.contains('panel-show');
        panel.classList.toggle('panel-show');
        trigger.querySelector('.icon').innerText = isShow ? "🐱" : "✖";
    };

    document.getElementById('p-btn').onclick = parsePage;
    document.getElementById('goto-top').onclick = () => window.scrollTo({ top: 0, behavior: 'smooth' });

    const onOptionChange = () => {
        document.querySelectorAll('.e-btn').forEach(b => b.disabled = true);
        const pBtn = document.getElementById('p-btn');
        pBtn.innerText = "选项改变，请重新解析";
        pBtn.classList.remove('success-green');
        pBtn.classList.add('highlight-red');
    };
    document.getElementById('c-ans').onchange = onOptionChange;
    document.getElementById('c-analysis').onchange = onOptionChange;

    panel.onclick = async (e) => {
        const type = e.target.getAttribute('data-type');
        if (!type || e.target.disabled) return;
        createRipple(e);

        // 尝试多种方式获取文件名
        function getFileName() {
            // 需要过滤的无效标题（通知、弹窗等）
            const invalidTitles = ['功能升级通知', '系统通知', '温馨提示', '提示', '通知', '公告'];

            function isValidTitle(t) {
                if (!t || t.length < 2 || t.length > 100) return false;
                return !invalidTitles.some(invalid => t.includes(invalid));
            }

            // 从页面及所有 iframe 中查找当前章节名称
            function getChapterName() {
                const genericTitles = ['学生学习页面', '课程学习', '学习通', '超星学习通', '章节测验', '作业', '考试', '章节', '任务点'];
                const chapterSelectors = [
                    '.posCatalog_active .catalog_name',
                    '.posCatalog_select.posCatalog_active .catalog_name',
                    '.catalog_item.active .catalog_name',
                    '.chapter_item.currents .catalog_name',
                    '#coursetree .currents .catalog_name',
                    '.chapter-title',
                    '.chapter_title',
                    '.section-title',
                    '.chapterTitle',
                    '.prev_title',
                    '#dct1',
                    '.posCatalog_active .posCatalog_name',
                    '.posCatalog_active',
                    '.chapter_item.currents',
                    '#coursetree .currents'
                ];

                function normalize(t) {
                    return (t || '').replace(/\s+/g, ' ').trim();
                }

                function isValidChapter(t) {
                    if (!isValidTitle(t)) return false;
                    if (genericTitles.some(g => t === g)) return false;
                    return true;
                }

                function pickFromDoc(doc, depth) {
                    if (!doc || depth > 4) return null;

                    // 1) 当前激活的章节节点 / 章节标题元素
                    for (const sel of chapterSelectors) {
                        let nodes;
                        try { nodes = doc.querySelectorAll(sel); } catch(e) { continue; }
                        for (const node of nodes) {
                            const titleAttr = node.getAttribute && node.getAttribute('title');
                            const txt = normalize((node.innerText || node.textContent || ''));
                            if (isValidChapter(titleAttr) && titleAttr.trim().length >= 2) return titleAttr.trim();
                            if (isValidChapter(txt)) return txt;
                        }
                    }

                    // 2) iframe 文档自身的 title（排除通用标题）
                    try {
                        const t = normalize(doc.title);
                        if (isValidChapter(t) && !t.includes('学生学习')) return t;
                    } catch(e) {}

                    // 3) 递归查找子 iframe
                    let iframes = [];
                    try { iframes = doc.querySelectorAll('iframe'); } catch(e) {}
                    for (const iframe of iframes) {
                        try {
                            const innerDoc = iframe.contentDocument || iframe.contentWindow.document;
                            if (!innerDoc) continue;
                            const r = pickFromDoc(innerDoc, depth + 1);
                            if (r) return r;
                        } catch(e) { continue; }
                    }
                    return null;
                }

                // 优先从测验/学习内容 iframe 读取章节名，再从主文档读取
                try {
                    const frameNames = pageMode === 'inclass'
                        ? ['frame_content-hd', 'frame_content']
                        : ['frame_content', 'frame_content-hd'];
                    for (const fn of frameNames) {
                        try {
                            const frame = window.frames[fn];
                            if (frame && frame.document) {
                                const r = pickFromDoc(frame.document, 0);
                                if (r) return r;
                            }
                        } catch(e) {}
                    }
                } catch(e) {}

                return pickFromDoc(document, 0);
            }


            // 1. 尝试作业页面的标题
            const markTitle = document.querySelector('.mark_title')?.innerText.trim();
            if (isValidTitle(markTitle)) return markTitle;

            // 1.5 尝试获取当前章节名称（优先于通用的“学生学习页面”标题）
            const chapterName = getChapterName();
            if (chapterName) return chapterName;

            // 2. 尝试通用标题元素
            const h3 = document.querySelector('h3')?.innerText.trim();
            if (isValidTitle(h3)) return h3;

            // 3. 尝试从 iframe 内部获取标题
            if (pageMode === 'quiz') {
                try {
                    const frame = window.frames['frame_content'];
                    if (frame) {
                        const doc = frame.document;
                        // 尝试获取章节标题
                        const chapterTitle = doc?.querySelector('.chapter-title, .section-title')?.innerText.trim();
                        if (isValidTitle(chapterTitle)) return chapterTitle;
                        // 尝试获取测验标题
                        const quizTitle = doc?.querySelector('.TiMu')?.closest('.chapter-section')?.querySelector('h2, h3')?.innerText.trim();
                        if (isValidTitle(quizTitle)) return quizTitle;
                    }
                } catch(e) {}
            } else if (pageMode === 'inclass') {
                try {
                    const frame = window.frames['frame_content-hd'];
                    if (frame) {
                        const doc = frame.document;
                        // 尝试获取当前活动标题
                        const activeTitle = doc?.querySelector('.activity-title, .exercise-title, .current-title')?.innerText.trim();
                        if (isValidTitle(activeTitle)) return activeTitle;
                        // 尝试获取列表中高亮/选中的项目标题
                        const selectedItem = doc?.querySelector('.active, .selected, .current')?.innerText.trim();
                        if (isValidTitle(selectedItem)) return selectedItem;
                        // 尝试获取 h2/h3
                        const heading = doc?.querySelector('h2, h3')?.innerText.trim();
                        if (isValidTitle(heading)) return heading;
                    }
                } catch(e) {}
            }

            // 4. 尝试 document.title 并清理
            const docTitle = document.title?.trim();
            if (docTitle) {
                // 去除常见的前后缀
                const cleaned = docTitle
                    .replace(/[-–—]\s*(超星|学习通|Chaoxing).*$/i, '')
                    .replace(/^(超星|学习通|Chaoxing)\s*[-–—]\s*/i, '')
                    .trim();
                if (isValidTitle(cleaned)) return cleaned;
            }

            // 5. 默认名称
            return pageMode === 'quiz' ? '章节测验导出' : pageMode === 'inclass' ? '随堂练习导出' : '作业导出';
        }

        const fName = getFileName().replace(/[\\/:\*\?\"<>\|]/g, "_");

        if (type === 'copy-md') {
            let mdText = `# ${fName}\n\n`;
            parsedData.forEach(q => {
                const titleMd = q.titleInlineRaw ? inlineToMarkdown(q.titleInlineRaw, q.titleImages, false, q.titleTables || []) : q.title;
                mdText += `### ${q.id}. [${q.type}] ${titleMd}\n`;
                if (q.optionInlines && q.optionInlines.length) {
                    q.optionInlines.forEach(o => mdText += `- ${inlineToMarkdown(o.text, o.images, false, o.tables || [])}\n`);
                } else {
                    q.options.forEach(opt => mdText += `- ${opt}\n`);
                }
                if (q.answer || q.answerInlineRaw) {
                    const ansMd = q.answerInlineRaw ? inlineToMarkdown(q.answerInline, q.answerInlineImages, false, q.answerInlineTables || []) : q.answer;
                    mdText += `\n> **正确答案：${ansMd}**\n`;
                }
                if (q.analysis) {
                    const anaMd = q.analysisInlineRaw ? inlineToMarkdown(q.analysisInline, q.analysisImages, false, q.analysisTables || []) : q.analysis;
                    mdText += `\n> **解析：${anaMd}**\n`;
                }
                mdText += `\n---\n`;
            });
            GM_setClipboard(mdText);
            addLog("Markdown 复制成功！");
            return;
        }

        addLog(`正在生成 ${type.toUpperCase()}...`);

        // 构建内嵌字体的 HTML（用于 HTML 导出）
        function buildRichHtml(fName, autoPrint) {
            const fontB64 = findFontInFrames(document, 0);
            const fontCss = fontB64 ? `@font-face{font-family:'font-cxsecret';src:url(data:application/font-ttf;charset=utf-8;base64,${fontB64})}` : '';
            const hasFont = !!fontB64;
            const bodyFont = hasFont ? "'font-cxsecret','SimSun',serif" : "'SimSun',serif";
            const printScript = autoPrint ? '<script>window.onload=function(){setTimeout(function(){window.print();},600)}</script>' : '';
            let html = `<!DOCTYPE html><html><head><meta charset="UTF-8"><title>${fName}</title><style>
${fontCss}
body{font-family:${bodyFont};max-width:210mm;margin:15mm auto;line-height:2.2;font-size:14px}
.cx{font-family:${bodyFont}}h1{text-align:center;font-size:20px}
.q{margin:12px 0;padding:8px;border-bottom:1px solid #eee}
.q img{max-width:100%;height:auto;margin:6px 0;border-radius:4px}
.q img.inline-img{display:inline;vertical-align:middle;max-height:1.8em;width:auto;margin:0 2px;border-radius:0}
.q img.block-img{display:block;max-width:100%;max-height:420px;width:auto;height:auto;margin:8px 0;border-radius:4px}
.q img{break-inside:avoid;page-break-inside:avoid}
.q .ans-block{display:block;break-inside:avoid;page-break-inside:avoid;margin:6px 0}
.q table{width:100%;border-collapse:collapse;margin:8px 0}
.q table td{padding:4px 8px;vertical-align:top}
.q table.qh-table{width:auto;max-width:100%;border-collapse:collapse;margin:8px 0;table-layout:auto}
.q table.qh-table td,.q table.qh-table th{border:1px solid #d0d7de;padding:6px 12px;text-align:center;vertical-align:middle}
.q table.qh-table img{display:inline;max-height:2em;vertical-align:middle}
.ans{color:#1a73e8;font-weight:bold}
.ana{color:#b45309;font-weight:bold}
@media print{body{margin:10mm}@page{size:A4;margin:10mm}}
</style>${printScript}</head><body><h1>${fName}</h1>`;
            parsedData.forEach(q => {
                // 题目标题（图片/公式内联在原文位置）
                let titleHtml;
                if (q.titleInlineRaw) {
                    titleHtml = inlineTextToHtml(hasFont ? q.titleInlineRaw : q.titleInline, q.titleImages, {
                        tables: q.titleTables || [],
                        lineClass: line => line.startsWith('答案：') ? 'ans' : 'cx'
                    });
                } else {
                    const titleText = (hasFont && q.rawTitle) ? q.rawTitle : q.title;
                    // 按 \n 拆分，答案行加蓝色样式
                    titleHtml = titleText.split('\n').map(line => {
                        if (line.startsWith('答案：')) return `<span class="ans">${line}</span>`;
                        return `<span class="cx">${line}</span>`;
                    }).join('<br>');
                }
                html += `<div class="q"><b>${q.id}. （${q.type}） ${titleHtml}</b>`;
                // 连线题：两列表格
                if (q.matchingGroups) {
                    const mg = q.matchingGroups;
                    const maxLen = Math.max(mg.group1.length, mg.group2.length);
                    html += '<table><tr><td><b>第1组</b></td><td><b>第2组</b></td></tr>';
                    for (let r = 0; r < maxLen; r++) {
                        html += `<tr><td>${mg.group1[r] || ''}</td><td>${mg.group2[r] || ''}</td></tr>`;
                    }
                    html += '</table>';
                }
                // 题目图片（仅在未使用内联渲染时输出）
                if (!q.titleInlineRaw && q.titleImages && q.titleImages.length) {
                    q.titleImages.forEach(img => { html += `<br><img src="${img.src}" alt="${img.alt}">`; });
                }
                // 选项（图片/公式内联在原文位置）
                if (q.optionInlines && q.optionInlines.length) {
                    html += '<br>' + q.optionInlines.map(o => inlineTextToHtml(hasFont ? o.raw : o.text, o.images, { tables: o.tables || [], fontClass: 'cx' })).join('<br>');
                } else {
                    const opts = (hasFont && q.rawOptions && q.rawOptions.length) ? q.rawOptions : q.options;
                    if (opts.length) html += '<br>' + opts.map(o => `<span class="cx">${o}</span>`).join('<br>');
                    // 选项图片
                    if (q.optionImages && q.optionImages.length) {
                        q.optionImages.forEach(img => { html += `<br><img src="${img.src}" alt="${img.alt}">`; });
                    }
                }
                if (q.matchingAnswer) {
                    html += '<br><span class="ans">【答案】：</span><table style="width:auto;margin:4px 0"><tr><td><b>序号</b></td><td><b>匹配项</b></td></tr>';
                    q.matchingAnswer.forEach(p => { html += `<tr><td>${p.left}</td><td>${p.right}</td></tr>`; });
                    html += '</table>';
                } else if (q.answer || q.answerInlineRaw) {
                    html += '<div class="ans-block">';
                    if (q.answerInlineRaw) {
                        html += `<span class="ans">【答案】：</span>` + inlineTextToHtml(hasFont ? q.answerInlineRaw : q.answerInline, q.answerInlineImages, { tables: q.answerInlineTables || [], fontClass: 'ans' });
                    } else {
                        html += `<span class="ans">【答案】：${q.answer}</span>`;
                    }
                    html += '</div>';
                }
                // 答案图片（仅在未使用内联渲染时输出）
                if (!q.answerInlineRaw && q.ansImages && q.ansImages.length) {
                    q.ansImages.forEach(img => { html += `<br><img src="${img.src}" alt="${img.alt}">`; });
                }
                // 答案解析（图片/公式内联在原文位置）
                if (q.analysisInlineRaw) {
                    html += `<br><span class="ana">【解析】：</span>` + inlineTextToHtml(hasFont ? q.analysisInlineRaw : q.analysisInline, q.analysisImages, { tables: q.analysisTables || [], fontClass: 'cx' });
                } else {
                    const anaText = (hasFont && q.rawAnalysis) ? q.rawAnalysis : q.analysis;
                    if (anaText) {
                        const anaHtml = anaText.split('\n').map(line => `<span class="cx">${line}</span>`).join('<br>');
                        html += `<br><span class="ana">【解析】：</span>${anaHtml}`;
                    }
                    if (q.analysisImages && q.analysisImages.length) {
                        q.analysisImages.forEach(img => { html += `<br><img src="${img.src}" alt="${img.alt}">`; });
                    }
                }
                html += '</div>';
            });
            html += '</body></html>';
            return { html, hasFont };
        }

        if (type === 'docx') {
            // Word 导出：用 docx 库 + 解码后的文字 + 图片
            const { Document, Packer, Paragraph, TextRun, ImageRun, AlignmentType, Table, TableRow, TableCell, WidthType, BorderStyle } = window.docx;

            // 下载图片为 base64 buffer
            async function fetchImageAsBuffer(url) {
                try {
                    const resp = await fetch(url);
                    if (!resp.ok) return null;
                    const blob = await resp.blob();
                    return new Promise(resolve => {
                        const reader = new FileReader();
                        reader.onloadend = () => resolve(reader.result);
                        reader.readAsArrayBuffer(blob);
                    });
                } catch(e) { return null; }
            }

            // 获取图片尺寸（限制宽度为 450 twips ≈ 8cm）
            function makeImageRun(buffer, maxWidth) {
                return new ImageRun({
                    data: new Uint8Array(buffer),
                    transformation: { width: maxWidth || 450, height: 300 },
                    type: 'png',
                });
            }

            // 获取图片 blob（用于内联图片）
            async function fetchImageBlob(url) {
                try {
                    const resp = await fetch(url);
                    if (!resp.ok) return null;
                    return await resp.blob();
                } catch(e) { return null; }
            }

            function blobToArrayBuffer(blob) {
                return new Promise(resolve => {
                    const reader = new FileReader();
                    reader.onloadend = () => resolve(reader.result);
                    reader.onerror = () => resolve(null);
                    reader.readAsArrayBuffer(blob);
                });
            }

            function getBlobImageSize(blob) {
                return new Promise(resolve => {
                    let done = false;
                    let timer = null;
                    const finish = (w, h) => {
                        if (done) return;
                        done = true;
                        if (timer) clearTimeout(timer);
                        resolve({ width: w || 60, height: h || 20 });
                    };
                    timer = setTimeout(() => finish(60, 20), 1500);
                    try {
                        if (typeof window.createImageBitmap === 'function') {
                            window.createImageBitmap(blob).then(bmp => finish(bmp.width, bmp.height)).catch(() => finish(60, 20));
                            return;
                        }
                    } catch(e) {}
                    try {
                        const url = URL.createObjectURL(blob);
                        const img = new Image();
                        img.onload = () => { URL.revokeObjectURL(url); finish(img.naturalWidth || img.width, img.naturalHeight || img.height); };
                        img.onerror = () => { URL.revokeObjectURL(url); finish(60, 20); };
                        img.src = url;
                    } catch(e) { finish(60, 20); }
                });
            }

            function imageTypeFromBlob(blob) {
                const t = (blob && blob.type) || '';
                if (t.includes('jpeg') || t.includes('jpg')) return 'jpg';
                if (t.includes('gif')) return 'gif';
                if (t.includes('bmp')) return 'bmp';
                if (t.includes('svg')) return 'svg';
                return 'png';
            }

            // 将内联文本拆成 docx 的 TextRun / ImageRun（图片按原位置插入）
            async function buildInlineRuns(text, images, opts = {}) {
                const { decode = false, bold = false, color = null, font = 'SimSun', size = 20, maxHeight = 22 } = opts;
                const runs = [];
                const str = decode ? decodeText(text) : text;
                // 整行只有一张图片（如纯图片答案）：允许更大的展示尺寸
                const blockOnly = /^\u0001IMG(\d+)\u0001$/.test(str.trim());
                const effMaxHeight = blockOnly ? 320 : maxHeight;
                const effMaxWidth = blockOnly ? 480 : 400;
                const tokens = str.split(/(\u0001(?:IMG|TBL)\d+\u0001)/g);
                const tables = opts.tables || [];
                for (const tok of tokens) {
                    if (!tok) continue;
                    const tblMatch = tok.match(/^\u0001TBL(\d+)\u0001$/);
                    if (tblMatch) {
                        const tb = tables[Number(tblMatch[1])];
                        if (tb && tb.plain) {
                            const runOpts = { text: tb.plain.replace(/\n/g, '  '), font, size };
                            if (color) runOpts.color = color;
                            runs.push(new TextRun(runOpts));
                        }
                        continue;
                    }
                    const m = tok.match(/^\u0001IMG(\d+)\u0001$/);
                    if (m) {
                        const img = images && images[Number(m[1])];
                        if (!img) continue;
                        const blob = await fetchImageBlob(img.src);
                        if (!blob) continue;
                        const buffer = await blobToArrayBuffer(blob);
                        if (!buffer) continue;
                        const natural = await getBlobImageSize(blob);
                        const isBlockImg = blockOnly || img.isFormula === false;
                        const imgMaxHeight = isBlockImg ? 320 : maxHeight;
                        const imgMaxWidth = isBlockImg ? 480 : 400;
                        let width = natural.width, height = natural.height;
                        if (height > imgMaxHeight) { const scale = imgMaxHeight / height; width = Math.max(1, Math.round(width * scale)); height = imgMaxHeight; }
                        if (width > imgMaxWidth) { const scale = imgMaxWidth / width; width = imgMaxWidth; height = Math.max(1, Math.round(height * scale)); }
                        runs.push(new ImageRun({
                            data: new Uint8Array(buffer),
                            transformation: { width, height },
                            type: imageTypeFromBlob(blob),
                        }));
                    } else {
                        const runOpts = { text: tok, bold, font, size };
                        if (color) runOpts.color = color;
                        runs.push(new TextRun(runOpts));
                    }
                }
                return runs;
            }

            const children = [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: fName, bold: true, font: "SimHei", size: 36 })] })];

            for (const q of parsedData) {
                // 标题含 \n 时拆成多行（连线题配对项、阅读理解子题）；图片/公式内联在原文位置
                const titleSrc = q.titleInlineRaw || q.title;
                const titleLines = titleSrc.split('\n');
                const firstLineRuns = await buildInlineRuns(titleLines[0], q.titleImages, { tables: q.titleTables || [], bold: true, font: "SimHei", size: 22 });
                children.push(new Paragraph({ spacing: { before: 150, line: 240 }, children: [
                    new TextRun({ text: `${q.id}. `, bold: true, font: "SimHei", size: 22 }),
                    new TextRun({ text: `（${q.type}）`, font: "KaiTi", size: 22 }),
                    ...firstLineRuns
                ]}));
                for (let li = 1; li < titleLines.length; li++) {
                    const line = titleLines[li];
                    const plainLine = line.replace(/\u0001IMG\d+\u0001/g, '').trim();
                    // 答案行用蓝色
                    if (plainLine.startsWith('答案：')) {
                        const runs = await buildInlineRuns(line, q.titleImages, { tables: q.titleTables || [], bold: true, color: "1a73e8", font: "SimSun", size: 20 });
                        children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: runs }));
                    } else {
                        const runs = await buildInlineRuns(line, q.titleImages, { tables: q.titleTables || [], font: "SimSun", size: 20 });
                        children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: runs }));
                    }
                }

                // 连线题：两列表格
                if (q.matchingGroups) {
                    const noBorder = { style: BorderStyle.NONE, size: 0 };
                    const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };
                    const tableRows = [];
                    // 表头
                    tableRows.push(new TableRow({ children: [
                        new TableCell({ borders: noBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "第1组", bold: true, font: "SimHei", size: 22 })] })] }),
                        new TableCell({ borders: noBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "第2组", bold: true, font: "SimHei", size: 22 })] })] }),
                    ]}));
                    const maxLen = Math.max(q.matchingGroups.group1.length, q.matchingGroups.group2.length);
                    for (let r = 0; r < maxLen; r++) {
                        tableRows.push(new TableRow({ children: [
                            new TableCell({ borders: noBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: q.matchingGroups.group1[r] || '', font: "SimSun", size: 20 })] })] }),
                            new TableCell({ borders: noBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: q.matchingGroups.group2[r] || '', font: "SimSun", size: 20 })] })] }),
                        ]}));
                    }
                    children.push(new Table({ rows: tableRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
                }

                // 题目图片（仅在未使用内联渲染时输出）
                if (!q.titleInlineRaw && q.titleImages && q.titleImages.length) {
                    for (const img of q.titleImages) {
                        const buf = await fetchImageAsBuffer(img.src);
                        if (buf) {
                            children.push(new Paragraph({ spacing: { line: 240 }, children: [makeImageRun(buf)] }));
                        }
                    }
                }

                // 选项（图片/公式内联在原文位置）
                if (q.optionInlines && q.optionInlines.length) {
                    for (const opt of q.optionInlines) {
                        const runs = await buildInlineRuns(opt.text, opt.images, { tables: opt.tables || [], font: "SimSun", size: 20 });
                        children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: runs }));
                    }
                } else {
                    q.options.forEach(opt => children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: [new TextRun({ text: opt, font: "SimSun", size: 20 })] })));

                    // 选项图片
                    if (q.optionImages && q.optionImages.length) {
                        for (const img of q.optionImages) {
                            const buf = await fetchImageAsBuffer(img.src);
                            if (buf) {
                                children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: [makeImageRun(buf)] }));
                            }
                        }
                    }
                }

                if (q.matchingAnswer) {
                    children.push(new Paragraph({ spacing: { line: 240 }, children: [new TextRun({ text: '【答案】：', bold: true, color: "1a73e8", font: "SimSun", size: 20 })] }));
                    const ansNoBorder = { style: BorderStyle.NONE, size: 0 };
                    const ansNoBorders = { top: ansNoBorder, bottom: ansNoBorder, left: ansNoBorder, right: ansNoBorder };
                    const ansTableRows = [];
                    ansTableRows.push(new TableRow({ children: [
                        new TableCell({ borders: ansNoBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "序号", bold: true, font: "SimHei", size: 22 })] })] }),
                        new TableCell({ borders: ansNoBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: "匹配项", bold: true, font: "SimHei", size: 22 })] })] }),
                    ]}));
                    q.matchingAnswer.forEach(p => {
                        ansTableRows.push(new TableRow({ children: [
                            new TableCell({ borders: ansNoBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: p.left, font: "SimSun", size: 20 })] })] }),
                            new TableCell({ borders: ansNoBorders, width: { size: 50, type: WidthType.PERCENTAGE }, children: [new Paragraph({ children: [new TextRun({ text: p.right, font: "SimSun", size: 20 })] })] }),
                        ]}));
                    });
                    children.push(new Table({ rows: ansTableRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
                } else if (q.answer || q.answerInlineRaw) {
                    if (q.answerInlineRaw) {
                        const runs = await buildInlineRuns(q.answerInlineRaw, q.answerInlineImages, { tables: q.answerInlineTables || [], bold: true, color: "1a73e8", font: "SimSun", size: 20 });
                        children.push(new Paragraph({ spacing: { line: 240 }, children: [
                            new TextRun({ text: '【答案】：', bold: true, color: "1a73e8", font: "SimSun", size: 20 }),
                            ...runs
                        ]}));
                    } else {
                        children.push(new Paragraph({ spacing: { line: 240 }, children: [new TextRun({ text: `【答案】：${q.answer}`, bold: true, color: "1a73e8", font: "SimSun", size: 20 })] }));
                    }
                }

                // 答案图片（仅在未使用内联渲染时输出）
                if (!q.answerInlineRaw && q.ansImages && q.ansImages.length) {
                    for (const img of q.ansImages) {
                        const buf = await fetchImageAsBuffer(img.src);
                        if (buf) {
                            children.push(new Paragraph({ spacing: { line: 240 }, children: [makeImageRun(buf)] }));
                        }
                    }
                }

                // 答案解析（图片/公式内联在原文位置）
                if (q.analysisInlineRaw) {
                    const anaLines = q.analysisInlineRaw.split('\n');
                    const firstRuns = await buildInlineRuns(anaLines[0], q.analysisImages, { tables: q.analysisTables || [], color: "b45309", font: "SimSun", size: 20 });
                    children.push(new Paragraph({ spacing: { line: 240 }, children: [
                        new TextRun({ text: '【解析】：', bold: true, color: "b45309", font: "SimHei", size: 20 }),
                        ...firstRuns
                    ]}));
                    for (let li = 1; li < anaLines.length; li++) {
                        const runs = await buildInlineRuns(anaLines[li], q.analysisImages, { tables: q.analysisTables || [], color: "b45309", font: "SimSun", size: 20 });
                        children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: runs }));
                    }
                } else {
                    if (q.analysis) {
                        const anaLines = q.analysis.split('\n');
                        children.push(new Paragraph({ spacing: { line: 240 }, children: [
                            new TextRun({ text: '【解析】：', bold: true, color: "b45309", font: "SimHei", size: 20 }),
                            new TextRun({ text: anaLines[0], color: "b45309", font: "SimSun", size: 20 })
                        ]}));
                        for (let li = 1; li < anaLines.length; li++) {
                            children.push(new Paragraph({ spacing: { line: 240 }, indent: { left: 420 }, children: [
                                new TextRun({ text: anaLines[li], color: "b45309", font: "SimSun", size: 20 })
                            ]}));
                        }
                    }
                    if (q.analysisImages && q.analysisImages.length) {
                        for (const img of q.analysisImages) {
                            const buf = await fetchImageAsBuffer(img.src);
                            if (buf) {
                                children.push(new Paragraph({ spacing: { line: 240 }, children: [makeImageRun(buf)] }));
                            }
                        }
                    }
                }
            }

            saveAs(await Packer.toBlob(new Document({ sections: [{ children }] })), `${fName}.docx`);
            addLog("Word 已导出（含图片）");
        } else if (type === 'xlsx') {
            const ws = XLSX.utils.json_to_sheet(parsedData.map(d => ({ "题号": d.id, "类型": d.type, "题目": d.title, "选项": d.options.join(" | "), "答案": d.answer, "解析": d.analysis })));
            const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
            XLSX.writeFile(wb, `${fName}.xlsx`);
            addLog("Excel 已导出（使用内置映射表解码）");
        } else if (type === 'html') {
            // HTML 导出：内嵌字体 → 完全无乱码，推荐用于章节测验
            const { html, hasFont } = buildRichHtml(fName);
            const blob = new Blob([html], {type:'text/html;charset=utf-8'});
            saveAs(blob, `${fName}.html`);
            addLog(hasFont ? "HTML 已导出（内嵌字体，完全无乱码！）" : "HTML 已导出（未找到字体，使用内置映射）");
        } else if (type === 'pdf') {
            if (pageMode === 'quiz') {
                // 章节测验：HTML内嵌字体 → 新窗口，HTML内部自动触发打印
                const { html } = buildRichHtml(fName, true);
                const blob = new Blob([html], {type:'text/html;charset=utf-8'});
                const url = URL.createObjectURL(blob);
                const w = window.open(url, '_blank');
                if (!w) { addLog("弹窗被拦截！请允许此网站弹出窗口后重试"); return; }
                addLog("请在打印对话框中选择「另存为PDF」→ 保存");
                setTimeout(() => URL.revokeObjectURL(url), 120000);
            } else {
                // 作业/随堂练习：先将图片转 base64 → 生成 HTML → 新窗口打印为 PDF
                addLog("正在下载图片...");
                async function urlToBase64(url) {
                    try {
                        const resp = await fetch(url);
                        if (!resp.ok) return url;
                        const blob = await resp.blob();
                        return new Promise(resolve => {
                            const reader = new FileReader();
                            reader.onloadend = () => resolve(reader.result);
                            reader.readAsDataURL(blob);
                        });
                    } catch(e) { return url; }
                }

                const allImgUrls = new Set();
                parsedData.forEach(q => {
                    (q.titleImages || []).forEach(img => allImgUrls.add(img.src));
                    (q.optionImages || []).forEach(img => allImgUrls.add(img.src));
                    (q.optionInlines || []).forEach(o => (o.images || []).forEach(img => allImgUrls.add(img.src)));
                    (q.ansImages || []).forEach(img => allImgUrls.add(img.src));
                    (q.answerInlineImages || []).forEach(img => allImgUrls.add(img.src));
                    (q.analysisImages || []).forEach(img => allImgUrls.add(img.src));
                });

                const imgMap = {};
                for (const url of allImgUrls) {
                    imgMap[url] = await urlToBase64(url);
                }
                addLog(`图片下载完成，共 ${allImgUrls.size} 张`);

                // 构建 HTML（图片已转 base64，无需字体）
                let html = `<!DOCTYPE html><html><head><meta charset="UTF-8"><title>${fName}</title><style>
body{font-family:'SimSun',serif;max-width:210mm;margin:15mm auto;line-height:2.2;font-size:14px}
.q{margin:12px 0;padding:8px;border-bottom:1px solid #eee}
.q img{max-width:100%;height:auto;margin:6px 0;border-radius:4px}
.q img.inline-img{display:inline;vertical-align:middle;max-height:1.8em;width:auto;margin:0 2px;border-radius:0}
.q img.block-img{display:block;max-width:100%;max-height:420px;width:auto;height:auto;margin:8px 0;border-radius:4px}
.q img{break-inside:avoid;page-break-inside:avoid}
.q .ans-block{display:block;break-inside:avoid;page-break-inside:avoid;margin:6px 0}
.q table{width:100%;border-collapse:collapse;margin:8px 0}
.q table td{padding:4px 8px;vertical-align:top}
.ans{color:#1a73e8;font-weight:bold}
.ana{color:#b45309;font-weight:bold}
@media print{body{margin:10mm}@page{size:A4;margin:10mm}}
</style><script>window.onload=function(){setTimeout(function(){window.print();},600)}</script></head><body><h1 style="text-align:center">${fName}</h1>`;
                parsedData.forEach(q => {
                    // 题目标题（图片/公式内联在原文位置）
                    let titleHtml;
                    if (q.titleInlineRaw) {
                        titleHtml = inlineTextToHtml(q.titleInlineRaw, q.titleImages, {
                            tables: q.titleTables || [],
                            imgSrcMap: imgMap,
                            lineClass: line => line.startsWith('答案：') ? 'ans' : ''
                        });
                    } else {
                        titleHtml = q.title.split('\n').map(line => {
                            if (line.startsWith('答案：')) return `<span class="ans">${line}</span>`;
                            return line;
                        }).join('<br>');
                    }
                    html += `<div class="q"><b>${q.id}. （${q.type}） ${titleHtml}</b>`;
                    // 连线题：两列表格
                    if (q.matchingGroups) {
                        const mg = q.matchingGroups;
                        const maxLen = Math.max(mg.group1.length, mg.group2.length);
                        html += '<table><tr><td><b>第1组</b></td><td><b>第2组</b></td></tr>';
                        for (let r = 0; r < maxLen; r++) {
                            html += `<tr><td>${mg.group1[r] || ''}</td><td>${mg.group2[r] || ''}</td></tr>`;
                        }
                        html += '</table>';
                    }
                    if (!q.titleInlineRaw && q.titleImages && q.titleImages.length) {
                        q.titleImages.forEach(img => { html += `<br><img src="${imgMap[img.src] || img.src}" alt="${img.alt}">`; });
                    }
                    // 选项（图片/公式内联在原文位置）
                    if (q.optionInlines && q.optionInlines.length) {
                        html += '<br>' + q.optionInlines.map(o => inlineTextToHtml(o.text, o.images, { tables: o.tables || [], imgSrcMap: imgMap })).join('<br>');
                    } else {
                        if (q.optionImages && q.optionImages.length) {
                            q.optionImages.forEach(img => { html += `<br><img src="${imgMap[img.src] || img.src}" alt="${img.alt}">`; });
                        }
                        if (q.options.length) html += '<br>' + q.options.join('<br>');
                    }
                    if (q.matchingAnswer) {
                        html += '<br><span class="ans">【答案】：</span><table style="width:auto;margin:4px 0"><tr><td><b>序号</b></td><td><b>匹配项</b></td></tr>';
                        q.matchingAnswer.forEach(p => { html += `<tr><td>${p.left}</td><td>${p.right}</td></tr>`; });
                        html += '</table>';
                    } else if (q.answer || q.answerInlineRaw) {
                        html += '<div class="ans-block">';
                        if (q.answerInlineRaw) {
                            html += `<span class="ans">【答案】：</span>` + inlineTextToHtml(q.answerInlineRaw, q.answerInlineImages, { tables: q.answerInlineTables || [], imgSrcMap: imgMap, fontClass: 'ans' });
                        } else {
                            html += `<span class="ans">【答案】：${q.answer}</span>`;
                        }
                        html += '</div>';
                    }
                    if (!q.answerInlineRaw && q.ansImages && q.ansImages.length) {
                        q.ansImages.forEach(img => { html += `<br><img src="${imgMap[img.src] || img.src}" alt="${img.alt}">`; });
                    }
                    // 答案解析（图片/公式内联在原文位置）
                    if (q.analysisInlineRaw) {
                        html += `<br><span class="ana">【解析】：</span>` + inlineTextToHtml(q.analysisInlineRaw, q.analysisImages, { tables: q.analysisTables || [], imgSrcMap: imgMap, fontClass: 'ana' });
                    } else {
                        if (q.analysis) {
                            const anaHtml = q.analysis.split('\n').map(l => `<span class="ana">${l}</span>`).join('<br>');
                            html += `<br><span class="ana">【解析】：</span>${anaHtml}`;
                        }
                        if (q.analysisImages && q.analysisImages.length) {
                            q.analysisImages.forEach(img => { html += `<br><img src="${imgMap[img.src] || img.src}" alt="${img.alt}">`; });
                        }
                    }
                    html += '</div>';
                });
                html += '</body></html>';

                const blob = new Blob([html], {type:'text/html;charset=utf-8'});
                const url = URL.createObjectURL(blob);
                const w = window.open(url, '_blank');
                if (!w) { addLog("弹窗被拦截！请允许此网站弹出窗口后重试"); return; }
                addLog("请在打印对话框中选择「另存为PDF」→ 保存");
                setTimeout(() => URL.revokeObjectURL(url), 120000);
            }
        }
    };
})();
