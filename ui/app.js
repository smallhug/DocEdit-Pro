window.addEventListener('pywebviewready', async () => {
    const settings = await window.pywebview.api.get_settings();
    if (settings) {
        if (settings.alignment) document.getElementById('alignment').value = settings.alignment;
        if (settings.scale_ratio) document.getElementById('scale-ratio').value = settings.scale_ratio;
        if (settings.rename_prefix !== undefined) document.getElementById('rename-prefix').value = settings.rename_prefix;
        if (settings.rename_suffix !== undefined) document.getElementById('rename-suffix').value = settings.rename_suffix;
    }
});

let matchData = {};
let lastResultPaths = [];

function addDocPath() {
    const container = document.getElementById('doc-paths-container');
    const rows = container.querySelectorAll('.path-row');
    const index = rows.length;
    
    const row = document.createElement('div');
    row.className = 'path-row';
    row.dataset.index = index;
    row.innerHTML = `
        <div class="field-with-btn">
            <input type="text" class="doc-path-input" placeholder="请选择 .docx 文件" readonly>
            <button class="icon-btn" onclick="selectDocFile(this)">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"></path><path d="M13 2v7h7"></path></svg>
            </button>
            <button class="icon-btn remove-btn" onclick="removePath(this, 'doc')">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
            </button>
        </div>
    `;
    container.appendChild(row);
}

function addImgDir() {
    const container = document.getElementById('img-dirs-container');
    const rows = container.querySelectorAll('.path-row');
    const index = rows.length;
    
    const row = document.createElement('div');
    row.className = 'path-row';
    row.dataset.index = index;
    row.innerHTML = `
        <div class="field-with-btn">
            <input type="text" class="img-dir-input" placeholder="请选择图片文件夹" readonly>
            <button class="icon-btn" onclick="selectImgFolder(this)">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"></path></svg>
            </button>
            <button class="icon-btn remove-btn" onclick="removePath(this, 'img')">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>
            </button>
        </div>
    `;
    container.appendChild(row);
}

function removePath(btn, type) {
    const row = btn.closest('.path-row');
    const container = row.parentElement;
    const rows = container.querySelectorAll('.path-row');
    
    if (rows.length > 1) {
        row.remove();
        triggerAutoScan();
    }
}

function formatPath(path) {
    if (!path) return '';
    const parts = path.split(/[\\/]/);
    const filename = parts.pop();
    const dir = parts.join('\\');
    return `${filename} - ${dir}`;
}

async function selectDocFile(btn) {
    const paths = await window.pywebview.api.select_files();
    if (paths && paths.length > 0) {
        const container = document.getElementById('doc-paths-container');
        const firstInput = btn.parentElement.querySelector('.doc-path-input');
        firstInput.value = formatPath(paths[0]);
        firstInput.dataset.fullPath = paths[0];
        
        for (let i = 1; i < paths.length; i++) {
            addDocPath();
            const rows = container.querySelectorAll('.path-row');
            const lastRow = rows[rows.length - 1];
            const input = lastRow.querySelector('.doc-path-input');
            input.value = formatPath(paths[i]);
            input.dataset.fullPath = paths[i];
        }
        
        triggerAutoScan();
    }
}

async function selectImgFolder(btn) {
    const path = await window.pywebview.api.select_folder();
    if (path) {
        const input = btn.parentElement.querySelector('.img-dir-input');
        input.value = path;
        triggerAutoScan();
    }
}

function getDocPaths() {
    const inputs = document.querySelectorAll('.doc-path-input');
    return Array.from(inputs).map(i => i.dataset.fullPath || i.value).filter(v => v);
}

function getImgDirs() {
    const inputs = document.querySelectorAll('.img-dir-input');
    return Array.from(inputs).map(i => i.value).filter(v => v);
}

async function selectOutputDir() {
    const path = await window.pywebview.api.select_folder();
    if (path) {
        const input = document.getElementById('output-dir-input');
        const clearBtn = document.getElementById('clear-output-btn');
        input.value = path;
        input.dataset.fullPath = path;
        clearBtn.style.display = 'flex';
    }
}

function clearOutputDir() {
    const input = document.getElementById('output-dir-input');
    const clearBtn = document.getElementById('clear-output-btn');
    input.value = '';
    delete input.dataset.fullPath;
    clearBtn.style.display = 'none';
}

function getOutputDir() {
    const input = document.getElementById('output-dir-input');
    return input.dataset.fullPath || '';
}

async function triggerAutoScan() {
    const docPaths = getDocPaths();
    const imgDirs = getImgDirs();
    
    if (docPaths.length === 0 || imgDirs.length === 0) {
        return;
    }
    
    updateStatus('🔍 正在扫描匹配...', 'processing');
    showLoading(true);
    
    matchData = {};
    
    for (const docPath of docPaths) {
        for (const imgDir of imgDirs) {
            const response = await window.pywebview.api.scan_matches(docPath, imgDir);
            if (response.success) {
                const docName = docPath.split(/[\\/]/).pop();
                if (!matchData[docPath]) {
                    matchData[docPath] = {
                        name: docName,
                        imgDir: imgDir,
                        matches: response.matches
                    };
                }
            }
        }
    }
    
    showLoading(false);
    renderMatchList();
    updateStatus('✅ 扫描完成', 'success');
}

function renderMatchList() {
    const container = document.getElementById('match-list');
    const placeholder = document.getElementById('match-list-placeholder');
    const countTag = document.getElementById('match-count');
    
    container.innerHTML = '';
    
    const docPaths = Object.keys(matchData);
    if (docPaths.length === 0) {
        placeholder.style.display = 'block';
        countTag.innerText = '已匹配成功 0 张图片';
        return;
    }
    
    placeholder.style.display = 'none';
    
    let totalMatched = 0;
    docPaths.forEach(docPath => {
        const docInfo = matchData[docPath];
        const matchedCount = docInfo.matches.filter(m => m.matched_img && m.matched_img !== "无").length;
        totalMatched += matchedCount;
    });
    
    countTag.innerText = `已匹配成功 ${totalMatched} 张图片`;
    
    const isSingleDoc = docPaths.length === 1;
    
    if (isSingleDoc) {
        const docPath = docPaths[0];
        const docInfo = matchData[docPath];
        renderSingleDoc(container, docPath, docInfo);
    } else {
        docPaths.forEach((docPath, index) => {
            const docInfo = matchData[docPath];
            renderDocGroup(container, docPath, docInfo, index);
        });
    }
}

function renderSingleDoc(container, docPath, docInfo) {
    docInfo.matches.forEach((item, idx) => {
        const div = document.createElement('div');
        div.className = 'match-item';
        
        const optionsHtml = item.options.map(opt => 
            `<option value="${opt}" ${opt === item.matched_img ? 'selected' : ''}>${opt}</option>`
        ).join('');
        
        div.innerHTML = `
            <div class="match-info">
                <h4>${item.heading}</h4>
            </div>
            <select class="match-select" data-doc="${docPath}" data-heading="${item.heading}">
                ${optionsHtml}
            </select>
        `;
        container.appendChild(div);
    });
}

function renderDocGroup(container, docPath, docInfo, index) {
    const matchedCount = docInfo.matches.filter(m => m.matched_img && m.matched_img !== "无").length;
    
    const group = document.createElement('div');
    group.className = 'doc-group';
    
    group.innerHTML = `
        <div class="doc-group-header" onclick="toggleGroup(this)">
            <div class="doc-name">
                <span>📄</span>
                <span>${docInfo.name}</span>
                <span class="match-count">(${matchedCount}/${docInfo.matches.length} 匹配)</span>
            </div>
            <span class="toggle-icon">▼</span>
        </div>
        <div class="doc-group-content">
        </div>
    `;
    
    const content = group.querySelector('.doc-group-content');
    docInfo.matches.forEach((item, idx) => {
        const div = document.createElement('div');
        div.className = 'match-item';
        
        const optionsHtml = item.options.map(opt => 
            `<option value="${opt}" ${opt === item.matched_img ? 'selected' : ''}>${opt}</option>`
        ).join('');
        
        div.innerHTML = `
            <div class="match-info">
                <h4>${item.heading}</h4>
            </div>
            <select class="match-select" data-doc="${docPath}" data-heading="${item.heading}">
                ${optionsHtml}
            </select>
        `;
        content.appendChild(div);
    });
    
    container.appendChild(group);
}

function toggleGroup(header) {
    const content = header.nextElementSibling;
    const icon = header.querySelector('.toggle-icon');
    
    if (content.classList.contains('collapsed')) {
        content.classList.remove('collapsed');
        icon.textContent = '▼';
    } else {
        content.classList.add('collapsed');
        icon.textContent = '▶';
    }
}

function escapeCssSelector(str) {
    return str.replace(/[\\'"():;<>~!@#$%^&*\[\]{}|`]/g, '\\$&');
}

async function startProcessing() {
    const docPaths = Object.keys(matchData);

    if (docPaths.length === 0) {
        alert('请先选择文档并扫描匹配');
        return;
    }

    const options = {
        alignment: document.getElementById('alignment').value,
        position: "标题下方",
        scale_ratio: document.getElementById('scale-ratio').value,
        page_protection: false,
        output_dir: getOutputDir(),
        rename_prefix: document.getElementById('rename-prefix').value,
        rename_suffix: document.getElementById('rename-suffix').value
    };

    const documents = docPaths.map(docPath => {
        const docInfo = matchData[docPath];
        const matchingMap = {};
        const escapedPath = escapeCssSelector(docPath);
        document.querySelectorAll(`.match-select[data-doc="${escapedPath}"]`).forEach(sel => {
            matchingMap[sel.dataset.heading] = sel.value;
        });
        return {
            doc_path: docPath,
            img_dir: docInfo.imgDir,
            matching_map: matchingMap,
            doc_name: docInfo.name
        };
    });

    setUIState(true);
    showProgress(true);
    clearResultList();
    updateStatus(`⏳ 正在并行处理 ${documents.length} 个文档...`, 'processing');

    const response = await window.pywebview.api.run_process_batch(documents, options);

    setUIState(false);
    showProgress(false);

    if (response.success) {
        lastResultPaths = response.paths;
        moveProgress(100);

        showResultModal(response.results, response.success_count, response.failed_count);

        if (response.failed_count > 0) {
            updateStatus(`⚠️ 完成！成功 ${response.success_count}/${response.total} 个文档`, 'warning');
        } else {
            updateStatus(`🎉 完成！成功处理 ${response.success_count} 个文档`, 'success');
        }
    } else {
        moveProgress(0);
        updateStatus(`❌ 处理失败: ${response.error}`, 'error');
    }
}

function moveProgress(percent) {
    document.getElementById('progress-fill').style.width = percent + '%';
}

function toggleResultList() {
    const container = document.getElementById('result-list-container');
    const content = container.querySelector('.result-list');
    const toggleText = document.getElementById('result-toggle-text');

    if (content.style.display === 'none') {
        content.style.display = 'block';
        toggleText.textContent = '收起';
    } else {
        content.style.display = 'none';
        toggleText.textContent = '展开';
    }
}

function showResultModal(results, successCount, failedCount) {
    const modal = document.getElementById('result-modal');
    const summary = document.getElementById('modal-result-summary');
    const list = document.getElementById('modal-result-list');

    summary.textContent = `成功 ${successCount} 个，失败 ${failedCount} 个`;
    list.innerHTML = '';

    results.forEach(result => {
        const item = document.createElement('div');
        item.className = `modal-result-item ${result.success ? 'success' : 'error'}`;

        const filePath = result.path || '';
        const outputFileName = filePath ? filePath.split(/[\\/]/).pop() : '';
        const originalName = result.name || '未知文档';
        const displayName = filePath ? outputFileName : originalName;

        let statusHtml;
        if (result.success) {
            statusHtml = `<span class="modal-result-status success-click" onclick="openFileByPath('${filePath.replace(/\\/g, '\\\\').replace(/'/g, "\\'")}')">✅ 已生成 - 点击打开</span>`;
        } else {
            const errorMsg = result.error || '处理失败';
            statusHtml = `<span class="modal-result-status">❌ ${errorMsg}</span>`;
        }

        item.innerHTML = `
            <div class="modal-result-info">
                <span>📄</span>
                <span class="modal-result-name" title="${displayName}">${displayName}</span>
            </div>
            ${statusHtml}
        `;

        list.appendChild(item);
    });

    modal.style.display = 'flex';
}

function closeResultModal() {
    const modal = document.getElementById('result-modal');
    modal.style.display = 'none';
}

function clearResultList() {
    const container = document.getElementById('result-list-container');
    if (container) {
        container.style.display = 'none';
    }
}

function updateStatus(text, type) {
    const badge = document.getElementById('app-status');
    badge.innerText = text;
    badge.className = 'status-badge ' + type;
}

function showLoading(show) {
}

function showProgress(show) {
    const container = document.getElementById('main-progress');
    container.style.display = show ? 'block' : 'none';
    if (show) {
        document.getElementById('progress-fill').style.width = '10%';
        setTimeout(() => document.getElementById('progress-fill').style.width = '60%', 500);
    }
}

function setUIState(processing) {
    document.getElementById('btn-start').disabled = processing;
    document.getElementById('btn-start').style.opacity = processing ? 0.5 : 1;
}

async function openFileByPath(path) {
    if (path) {
        await window.pywebview.api.open_file(path);
    }
}

async function openResult() {
    if (lastResultPaths.length > 0) {
        if (lastResultPaths.length === 1) {
            await window.pywebview.api.open_file(lastResultPaths[0]);
        } else {
            const firstPath = lastResultPaths[0];
            const lastSep = Math.max(firstPath.lastIndexOf('\\'), firstPath.lastIndexOf('/'));
            const dir = firstPath.substring(0, lastSep);
            await window.pywebview.api.open_file(dir);
        }
    }
}

async function saveSettings() {
    const settings = {
        alignment: document.getElementById('alignment').value,
        scale_ratio: document.getElementById('scale-ratio').value,
        rename_prefix: document.getElementById('rename-prefix').value,
        rename_suffix: document.getElementById('rename-suffix').value
    };
    await window.pywebview.api.save_settings(settings);
}
