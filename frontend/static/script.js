/**
 * 自动点检系统 - 统一前端
 * 多系统支持：侧边栏系统列表来自 /api/systems，
 * 点击系统切换 BASE（对应独立后端地址），所有请求发往当前系统后端。
 * 上传区/结果区按系统配置动态渲染。
 */

let SYSTEMS = [];          // 系统注册表
let BASE = '';             // 当前系统后端地址
let activeSystemId = null; // 当前系统 ID

document.addEventListener('DOMContentLoaded', async function () {
    initTabSwitch();
    initDragAndDrop();
    renderStaticTextBlocks();
    await loadSystems();
});

// ==================== 系统列表 / 切换 ====================
async function loadSystems() {
    try {
        const resp = await fetch('/api/systems');
        const data = await resp.json();
        SYSTEMS = data.systems || [];
        const menu = document.getElementById('systemMenu');
        menu.innerHTML = '';
        SYSTEMS.forEach(sys => {
            const li = document.createElement('li');
            li.textContent = sys.name;
            li.dataset.id = sys.id;
            li.addEventListener('click', () => switchSystem(sys));
            menu.appendChild(li);
        });
        if (SYSTEMS.length > 0) {
            await switchSystem(SYSTEMS[0]);
        }
    } catch (e) {
        console.error('加载系统列表失败:', e);
    }
}

async function switchSystem(sys) {
    activeSystemId = sys.id;
    BASE = sys.backend_url;
    document.getElementById('systemTitle').textContent = sys.name;
    document.querySelectorAll('#systemMenu li').forEach(li => {
        li.classList.toggle('active', li.dataset.id === sys.id);
    });
    // 清空当前页面状态
    resetUI();
    // 渲染该系统的数据上传区
    await renderUploadAreas();
    // 恢复该系统后端状态
    await restoreStatus();
}

function resetUI() {
    document.querySelectorAll('[id^="templateStatus_"]').forEach(el => el.textContent = '');
    document.querySelectorAll('[id^="fileStatus_"]').forEach(el => el.textContent = '');
    document.getElementById('resultStatus').textContent = '';
    renderDownloadButtons([]);
    document.getElementById('resultBox').style.display = 'none';
    document.getElementById('textBlocks').innerHTML = '';
    document.getElementById('progressArea').innerHTML = '';
}

// ==================== Tab 切换 ====================
function initTabSwitch() {
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.addEventListener('click', function () {
            switchTab(this.dataset.tab);
        });
    });
}

function switchTab(tabId) {
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tab === tabId);
    });
    document.querySelectorAll('.tab-pane').forEach(pane => {
        pane.classList.toggle('active', pane.id === tabId);
    });
}

// ==================== 状态恢复 ====================
async function restoreStatus() {
    if (!BASE) return;
    try {
        const resp = await fetch(BASE + '/api/status');
        const data = await resp.json();
        // 模板位状态（可能有多个模板）
        (data.templates || []).forEach(t => {
            const el = document.getElementById('templateStatus_' + t.key);
            if (el) el.textContent = t.uploaded ? '✅ 已上传: ' + (t.template_name || '模板') : '';
        });
        // 数据文件状态（动态上传区）
        document.querySelectorAll('[id^="fileStatus_"]').forEach(el => {
            const key = el.id.replace('fileStatus_', '');
            el.textContent = (data.data_files_uploaded && data.data_files_uploaded[key])
                ? '✅ ' + data.data_files_uploaded[key] : '';
        });
        // 结果状态 + 下载按钮（每份就绪的结果一个按钮）
        const readyNames = (data.templates || [])
            .filter(t => t.result_ready)
            .map(t => t.short_name || t.name);
        if (data.result_ready) {
            document.getElementById('resultStatus').textContent =
                '✅ 已生成结果' + (readyNames.length ? '（' + readyNames.join(' / ') + '）' : '');
        } else {
            document.getElementById('resultStatus').textContent = '';
        }
        renderDownloadButtons(data.downloads || []);
        // 点检文字按系统恢复：优先用后端缓存，后端没有时用浏览器本地缓存兜底。
        // 两个系统各自独立保存，互不影响（这是「切换系统后文字还在」的关键）。
        const serverTexts = (data.texts && Object.keys(data.texts).length > 0) ? data.texts : null;
        if (serverTexts) {
            renderTextBlocks(serverTexts);
            saveTextsCache(activeSystemId, serverTexts);
            document.getElementById('resultBox').style.display = 'block';
            showTextsMeta(data.texts_generated_at
                ? '文字生成于 ' + data.texts_generated_at + '（来自本机缓存）'
                : '（已恢复本次生成的文字）');
        } else {
            const localTexts = loadTextsCache(activeSystemId);
            if (localTexts) {
                renderTextBlocks(localTexts);
                document.getElementById('resultBox').style.display = 'block';
                showTextsMeta('（后端暂无缓存，显示本机保存的上一次文字）');
            } else {
                document.getElementById('resultBox').style.display = 'none';
                document.getElementById('textBlocks').innerHTML = '';
                showTextsMeta('');
            }
        }
    } catch (e) {
        console.error('恢复状态失败:', e);
    }
}

// ==================== 上传区动态渲染 ====================
/**
 * 模板上传位：按 /api/config 的 templates 渲染，一个模板一个上传框。
 * 每个框的 input 带 data-key="template" + data-slot="<模板key>"，
 * handleFile() 据此把文件传到对应的模板位。
 */
function renderTemplateAreas(templates) {
    const grid = document.getElementById('templateGrid');
    if (!grid) return;
    grid.innerHTML = '';
    if (!templates || templates.length === 0) {
        grid.innerHTML = '<p style="color:#6a7a8e;">本系统没有配置模板位。</p>';
        return;
    }
    templates.forEach(tpl => {
        const area = document.createElement('div');
        area.className = 'upload-area';
        area.id = 'uploadTpl_' + tpl.key;
        const p = document.createElement('p');
        p.textContent = '📤 ' + tpl.name + '（.xlsx）';
        const input = document.createElement('input');
        input.type = 'file';
        input.dataset.key = 'template';
        input.dataset.slot = tpl.key;
        input.accept = '.xlsx';
        const span = document.createElement('span');
        span.id = 'templateStatus_' + tpl.key;
        area.appendChild(p);
        area.appendChild(input);
        area.appendChild(span);
        grid.appendChild(area);
    });
    initDragAndDrop();
}

async function renderUploadAreas() {
    const grid = document.getElementById('dataGrid');
    grid.innerHTML = '';
    if (!BASE) return;
    try {
        const resp = await fetch(BASE + '/api/config');
        const cfg = await resp.json();
        renderTemplateAreas(cfg.templates || []);
        const sources = cfg.data_sources || [];
        if (sources.length === 0) {
            grid.innerHTML = '<p style="color:#6a7a8e;">本系统无需上传数据文件。</p>';
            return;
        }
        sources.forEach(src => {
            const area = document.createElement('div');
            area.className = 'upload-area';
            area.id = 'upload_' + src.key;
            const p = document.createElement('p');
            p.textContent = src.name + (src.note ? '（' + src.note + '）' : '');
            const input = document.createElement('input');
            input.type = 'file';
            input.dataset.key = src.key;
            input.accept = '.xlsx';
            const span = document.createElement('span');
            span.id = 'fileStatus_' + src.key;
            area.appendChild(p);
            area.appendChild(input);
            area.appendChild(span);
            grid.appendChild(area);
        });
        initDragAndDrop();
    } catch (e) {
        grid.innerHTML = '<p style="color:#c0392b;">加载配置失败，请确认系统后端已启动。</p>';
    }
}

// ==================== 拖拽上传 ====================
function initDragAndDrop() {
    document.querySelectorAll('.upload-area').forEach(area => {
        if (area.dataset.bound) return;
        area.dataset.bound = 'true';
        area.addEventListener('click', function (e) {
            if (e.target.tagName === 'INPUT') return;
            const input = this.querySelector('input[type="file"]');
            if (input) input.click();
        });
        area.addEventListener('dragover', function (e) {
            e.preventDefault();
            this.classList.add('dragover');
        });
        area.addEventListener('dragleave', function (e) {
            e.preventDefault();
            this.classList.remove('dragover');
        });
        area.addEventListener('drop', function (e) {
            e.preventDefault();
            this.classList.remove('dragover');
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                handleFile(files[0], this.querySelector('input[type="file"]'));
            }
        });
        const input = area.querySelector('input[type="file"]');
        if (input) {
            input.addEventListener('change', function (e) {
                const file = this.files[0];
                if (!file) return;
                handleFile(file, this);
                this.value = '';
            });
        }
    });
}

function handleFile(file, input) {
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
        alert('仅支持 .xlsx 格式文件（不区分大小写）');
        return;
    }
    const key = input.dataset.key;
    if (key === 'template') {
        uploadTemplateFile(file, input.dataset.slot);
    } else {
        uploadDataFile(key, file);
    }
}

// ==================== 上传模板 ====================
async function uploadTemplateFile(file, slotKey) {
    const slot = slotKey || 'main';
    const statusEl = document.getElementById('templateStatus_' + slot);
    if (statusEl) statusEl.textContent = '⏳ 上传中...';
    const formData = new FormData();
    formData.append('file', file);
    formData.append('slot', slot);
    try {
        const resp = await fetch(BASE + '/api/upload_template', { method: 'POST', body: formData });
        const data = await resp.json();
        if (resp.ok) {
            if (statusEl) statusEl.textContent = '✅ 已上传: ' + data.filename;
            // 新模板上传后旧结果/旧点检文字已失效，清空显示（含本系统本地缓存）
            document.getElementById('resultStatus').textContent = '';
            renderDownloadButtons([]);
            document.getElementById('resultBox').style.display = 'none';
            document.getElementById('textBlocks').innerHTML = '';
            showTextsMeta('');
            clearTextsCache(activeSystemId);
            switchTab('tab2');
        } else {
            const msg = '❌ ' + (data.error || '未知错误');
            if (statusEl) statusEl.textContent = msg; else alert(msg);
        }
    } catch (e) {
        if (statusEl) statusEl.textContent = '❌ 网络错误'; else alert('网络错误');
        console.error(e);
    }
}

// ==================== 上传数据文件 ====================
async function uploadDataFile(key, file) {
    const formData = new FormData();
    formData.append('file', file);
    const statusEl = document.getElementById('fileStatus_' + key);
    statusEl.textContent = '⏳ 上传中...';
    try {
        const resp = await fetch(BASE + '/api/upload_data/' + encodeURIComponent(key), { method: 'POST', body: formData });
        const data = await resp.json();
        if (resp.ok) {
            statusEl.textContent = '✅ ' + data.filename;
        } else {
            statusEl.textContent = '❌ 上传失败: ' + (data.error || '未知错误');
        }
    } catch (e) {
        statusEl.textContent = '❌ 网络错误';
        console.error(e);
    }
}

// 在点检文字区顶部显示一行来源/时间说明（元素不存在时自动创建）
function showTextsMeta(text) {
    const box = document.getElementById('resultBox');
    const blocks = document.getElementById('textBlocks');
    if (!box) return;
    let el = document.getElementById('textsMeta');
    if (!el) {
        el = document.createElement('p');
        el.id = 'textsMeta';
        el.style.cssText = 'margin:0 0 8px;font-size:12px;color:#6a7a8e;';
        if (blocks && blocks.parentNode === box) {
            box.insertBefore(el, blocks);
        } else {
            box.appendChild(el);
        }
    }
    el.textContent = text || '';
}

// ==================== 渲染点检文字（生成 / 状态恢复共用） ====================
function renderTextBlocks(texts) {
    const blocks = document.getElementById('textBlocks');
    blocks.innerHTML = '';
    // 显式顺序：点评表A永远排第一（若存在），其余按后端返回顺序保持
    const preferredFirst = ['点评表A'];
    const keys = Object.keys(texts);
    keys.sort((a, b) => {
        const ra = preferredFirst.indexOf(a);
        const rb = preferredFirst.indexOf(b);
        return (ra === -1 ? 1 : ra) - (rb === -1 ? 1 : rb);
    });
    for (const title of keys) {
        const content = texts[title];
        // 每个点评文字占一个单元格，一行放两个；点评表A占整行
        const item = document.createElement('div');
        item.className = 'text-block-item' + (title === '点评表A' ? ' full-row' : '');
        const h = document.createElement('h5');
        h.textContent = title;
        // 每个点评文字的一键复制按钮
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'copy-btn';
        btn.textContent = '📋 一键复制';
        btn.addEventListener('click', function () {
            copyContent(content, btn);
        });
        h.appendChild(btn);
        const div = document.createElement('div');
        div.className = 'text-block';
        div.textContent = content;
        item.appendChild(h);
        item.appendChild(div);
        blocks.appendChild(item);
    }
}

// ==================== 上传模板页常驻信息（一键复制） ====================
const STATIC_TEXTS = [
    { title: '常用信息：', content: '在此填写常用文本内容，点击右侧按钮一键复制' },
];

function renderStaticTextBlocks() {
    const blocks = document.getElementById('staticTextBlocks');
    if (!blocks) return;
    for (const item of STATIC_TEXTS) {
        const h = document.createElement('h5');
        h.textContent = item.title;
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'copy-btn';
        btn.textContent = '📋 一键复制';
        btn.addEventListener('click', function () {
            copyContent(item.content, btn);
        });
        h.appendChild(btn);
        const div = document.createElement('div');
        div.className = 'text-block';
        div.textContent = item.content;
        blocks.appendChild(h);
        blocks.appendChild(div);
    }
}

// ==================== 分步执行：合并 / 文字 / 截图 / 下载 ====================
// 四个步骤各自一个按钮，一键点检 = 合并→文字→截图→下载 串联。
// 后端对应：/api/merge、/api/texts、/api/screenshots、/api/download、/api/process。
// 分步与一键调的是后端同一批函数，不会出现两套逻辑。
const STEP_BUTTONS = ['oneClickBtn', 'mergeBtn', 'textsBtn', 'shotsBtn'];

function setStepBusy(busy, label) {
    STEP_BUTTONS.forEach(id => {
        const el = document.getElementById(id);
        if (el) el.disabled = busy;
    });
    if (label !== undefined) setProgress(label);
}

function setProgress(msg) {
    const el = document.getElementById('progressArea');
    if (el) el.innerHTML = msg;
}

function markResultReady(downloads) {
    document.getElementById('resultStatus').textContent = '✅ 已生成结果';
    if (downloads) renderDownloadButtons(downloads);
}

// ④ 下载按钮：按后端返回的可下载模板渲染（一份=一个按钮，两份=两个按钮）
function renderDownloadButtons(list) {
    const box = document.getElementById('downloadSlots');
    if (!box) return;
    box.innerHTML = '';
    (list || []).forEach(d => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.textContent = '④ 下载' + (d.short_name || d.name || '文件');
        btn.addEventListener('click', function () { downloadSlot(d.key); });
        box.appendChild(btn);
    });
}

function downloadSlot(slotKey) {
    window.location.href = BASE + '/api/download?slot=' + encodeURIComponent(slotKey);
    // 后端在返回文件的同时把结果存到本地并生成截图，这两步失败时浏览器照样下载成功，
    // 所以下载后主动问一次状态，有失败就弹出来，避免用户以为已经存好了
    setTimeout(checkSaveWarning, 2000);
}

async function refreshDownloadButtons() {
    if (!BASE) return;
    try {
        const resp = await fetch(BASE + '/api/status');
        const data = await resp.json();
        renderDownloadButtons(data.downloads || []);
    } catch (e) {
        console.error('刷新下载按钮失败:', e);
    }
}

// ① 合并数据（写表 + 重算 + 排序）
async function mergeData() {
    setStepBusy(true, '⏳ ① 合并数据：写表 + 重算公式 + 排序（约 30~60 秒）…');
    try {
        const resp = await fetch(BASE + '/api/merge', { method: 'POST' });
        const data = await resp.json().catch(() => ({}));
        if (resp.ok) {
            setProgress('✅ ' + (data.message || '合并完成'));
            markResultReady();
            await refreshDownloadButtons();
            // 结果变了 → 旧文字作废，清掉显示与本地缓存，避免拿旧文字配新表
            document.getElementById('resultBox').style.display = 'none';
            document.getElementById('textBlocks').innerHTML = '';
            showTextsMeta('');
            clearTextsCache(activeSystemId);
        } else {
            setProgress('❌ 合并失败：' + (data.error || '未知错误'));
        }
    } catch (e) {
        setProgress('❌ 网络错误');
        console.error(e);
    } finally {
        setStepBusy(false);
    }
}

// ② 生成文字（读当前结果文件）
async function genTexts() {
    setStepBusy(true, '⏳ ② 生成文字…');
    try {
        const resp = await fetch(BASE + '/api/texts', { method: 'POST' });
        const data = await resp.json().catch(() => ({}));
        if (resp.ok && data.texts) {
            setProgress('✅ ' + (data.message || '文字已生成'));
            renderTextBlocks(data.texts);
            saveTextsCache(activeSystemId, data.texts);
            document.getElementById('resultBox').style.display = 'block';
            showTextsMeta('本次生成于 ' + new Date().toLocaleTimeString('zh-CN', { hour12: false }));
            markResultReady();
            await refreshDownloadButtons();
        } else {
            setProgress('❌ 生成文字失败：' + (data.error || '未知错误'));
        }
    } catch (e) {
        setProgress('❌ 网络错误');
        console.error(e);
    } finally {
        setStepBusy(false);
    }
}

// ③ 生成截图（只出 PNG，不再生成结果截图文档）
async function genShots() {
    setStepBusy(true, '⏳ ③ 生成截图：渲染 PNG（约 1 分钟）…');
    try {
        const resp = await fetch(BASE + '/api/screenshots', { method: 'POST' });
        const data = await resp.json().catch(() => ({}));
        if (resp.ok) {
            const where = data.image_dir
                ? '<br><span class="muted">' + data.image_dir + '</span>' : '';
            setProgress('✅ ' + (data.message || '截图已生成') + where);
            markResultReady();
            await refreshDownloadButtons();
        } else {
            setProgress('❌ 生成截图失败：' + (data.error || '未知错误'));
        }
    } catch (e) {
        setProgress('❌ 网络错误');
        console.error(e);
    } finally {
        setStepBusy(false);
    }
}

// ⚡ 一键点检：合并 → 文字 → 截图 → 下载
async function processFiles() {
    setStepBusy(true, '⏳ 一键点检 1/4：合并数据（写表 + 重算 + 排序）…');
    try {
        const resp = await fetch(BASE + '/api/process', { method: 'POST' });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) {
            setProgress('❌ ' + (data.error || '处理失败'));
            document.getElementById('resultStatus').textContent = '❌ ' + (data.error || '');
            return;
        }
        setProgress('⏳ 一键点检 2/4：生成文字…');
        if (data.texts) {
            renderTextBlocks(data.texts);
            saveTextsCache(activeSystemId, data.texts);
            document.getElementById('resultBox').style.display = 'block';
            showTextsMeta('本次生成于 ' + new Date().toLocaleTimeString('zh-CN', { hour12: false }));
        }
        setProgress('⏳ 一键点检 3/4：生成截图（约 1 分钟）…');
        const downloads = data.downloads || [];
        markResultReady(downloads);
        if (data.warning) alert('⚠️ ' + data.warning);
        if (downloads.length === 0) {
            setProgress('✅ ' + (data.message || '处理完成') + '（没有可下载的结果文件）');
            return;
        }
        // 浏览器一次只可靠地触发一个下载，所以自动下第一个；
        // 另一份文件已自动存到桌面，也可以点上方 ④ 按钮单独下载
        const first = downloads[0];
        const rest = downloads.slice(1).map(d => d.short_name || d.name).join('、');
        setProgress('✅ ' + (data.message || '处理完成') + '　→ 4/4 下载「'
            + (first.short_name || first.name) + '」'
            + (rest ? '；「' + rest + '」点上方 ④ 按钮下载（同样已存到桌面）' : ''));
        downloadSlot(first.key);
    } catch (e) {
        setProgress('❌ 网络错误');
        console.error(e);
    } finally {
        setStepBusy(false);
    }
}

// ==================== 点检文字本地缓存（按系统隔离） ====================
// 后端已把文字落到 each 系统自己的 uploads/texts_cache.json，这里再在浏览器侧
// 按系统 ID 存一份：切换系统/刷新页面时即使后端一时取不到，文字也不会丢。
function textsCacheKey(sysId) {
    return 'dianjian_texts_' + (sysId || 'unknown');
}

function saveTextsCache(sysId, texts) {
    try {
        if (texts && Object.keys(texts).length > 0) {
            sessionStorage.setItem(textsCacheKey(sysId), JSON.stringify(texts));
        }
    } catch (e) { /* 隐私模式等场景忽略 */ }
}

function loadTextsCache(sysId) {
    try {
        const raw = sessionStorage.getItem(textsCacheKey(sysId));
        return raw ? JSON.parse(raw) : null;
    } catch (e) {
        return null;
    }
}

function clearTextsCache(sysId) {
    try {
        sessionStorage.removeItem(textsCacheKey(sysId));
    } catch (e) { /* 忽略 */ }
}

// ==================== 重置 ====================
async function resetSystem() {
    if (!confirm('确定要清除当前系统的数据文件和结果文件吗？（模板和工作文件保留）')) return;
    try {
        const resp = await fetch(BASE + '/api/reset', { method: 'POST' });
        const data = await resp.json();
        if (resp.ok) {
            alert('已重置');
            document.querySelectorAll('[id^="fileStatus_"]').forEach(el => el.textContent = '');
            document.getElementById('resultStatus').textContent = '';
            renderDownloadButtons([]);
            document.getElementById('resultBox').style.display = 'none';
            document.getElementById('progressArea').innerHTML = '';
            // 重置后本系统的点检文字一并失效
            document.getElementById('textBlocks').innerHTML = '';
            showTextsMeta('');
            clearTextsCache(activeSystemId);
        } else {
            alert('重置失败: ' + (data.error || '未知错误'));
        }
    } catch (e) {
        alert('网络错误');
    }
}

// ==================== 一键复制 ====================
function copyContent(text, btn) {
    const done = () => {
        const old = btn.textContent;
        btn.textContent = '✅ 已复制';
        setTimeout(() => { btn.textContent = old; }, 1500);
    };
    if (navigator.clipboard && window.isSecureContext) {
        navigator.clipboard.writeText(text).then(done).catch(() => fallbackCopy(text, done));
    } else {
        fallbackCopy(text, done);
    }
}

function fallbackCopy(text, done) {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try {
        document.execCommand('copy');
        done();
    } catch (e) {
        alert('复制失败，请手动选择复制');
    }
    document.body.removeChild(ta);
}

// ==================== 下载结果 ====================
function downloadResult() {
    // 兼容旧调用：有下载按钮时点第一个（主表优先），没有就直接请求默认模板位
    const btn = document.querySelector('#downloadSlots button');
    if (btn) { btn.click(); return; }
    window.location.href = BASE + '/api/download';
    // 后端在返回文件的同时把结果存到本地并生成截图，这两步失败时浏览器照样下载成功，
    // 所以下载后主动问一次状态，有失败就弹出来，避免用户以为已经存好了
    setTimeout(checkSaveWarning, 2000);
}

async function checkSaveWarning() {
    try {
        const resp = await fetch(BASE + '/api/status');
        const data = await resp.json();
        if (data.last_warning) {
            alert('⚠️ ' + data.last_warning);
        }
    } catch (e) {
        console.error('检查保存状态失败:', e);
    }
}

// ==================== 在线编辑（移除） ====================
// 原 Handsontable 编辑页整体删除，配套后端 /api/sheet_names、/api/sheet_data、
// /api/update_cells 一并下线。要恢复请从 backup/ 下对应快照取回。

// 暴露全局函数
window.switchTab = switchTab;
window.uploadTemplateFile = uploadTemplateFile;
window.uploadDataFile = uploadDataFile;
window.processFiles = processFiles;
window.resetSystem = resetSystem;
window.downloadResult = downloadResult;
window.copyContent = copyContent;




