const fileInput = document.getElementById('fileInput');
const dropZone = document.getElementById('dropZone');
const btnExport = document.getElementById('btnExport');
const dedupToggle = document.getElementById('dedupToggle');
const countEl = document.getElementById('count');
const statusEl = document.getElementById('status');

let extractedData = [];
let currentFileName = 'codes';

// Оптимизированный сбор данных (Итеративный)
function getUitCodes(obj, useDedup) {
    const results = useDedup ? new Set() : [];
    const stack = [obj];

    while (stack.length > 0) {
    const current = stack.pop();
    if (!current || typeof current !== 'object') continue;

    if (Array.isArray(current)) {
        for (let i = current.length - 1; i >= 0; i--) stack.push(current[i]);
        continue;
    }

    if (typeof current.uit_code === 'string' && current.uit_code.trim()) {
        const val = current.uit_code.trim();
        useDedup ? results.add(val) : results.push(val);
    }

    if (Array.isArray(current.products)) {
        stack.push(current.products);
        continue;
    }

    for (const key in current) {
        if (typeof current[key] === 'object' && current[key] !== null) {
        stack.push(current[key]);
        }
    }
    }
    return useDedup ? Array.from(results) : results;
}

async function handleFile(file) {
    if (!file) return;
    statusEl.textContent = 'Обработка...';
    btnExport.disabled = true;
    currentFileName = file.name.replace(/\.[^/.]+$/, "");

    try {
    const text = await file.text();
    const json = JSON.parse(text);
    extractedData = getUitCodes(json, dedupToggle.checked);
    countEl.textContent = extractedData.length;
    
    if (extractedData.length > 0) {
        statusEl.textContent = 'Готово к скачиванию';
        btnExport.disabled = false;
    } else {
        statusEl.textContent = 'Коды не найдены';
    }
    } catch (e) {
    statusEl.textContent = 'Ошибка чтения файла';
    }
}

// Экспорт в Excel без заголовков и нумерации
btnExport.addEventListener('click', () => {
    if (!extractedData.length) return;

    // Формируем массив массивов: [[код1], [код2], ...]
    const aoa = extractedData.map(code => [code]);

    // Создаем лист сразу из данных
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    
    // Настройка ширины единственной колонки
    ws['!cols'] = [{ wch: 50 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "UIT List");

    XLSX.writeFile(wb, `${currentFileName}_list.xlsx`);
});

// File events
fileInput.addEventListener('change', (e) => handleFile(e.target.files[0]));

['dragenter', 'dragover'].forEach(name => {
    dropZone.addEventListener(name, (e) => { e.preventDefault(); dropZone.classList.add('dragover'); });
});
['dragleave', 'drop'].forEach(name => {
    dropZone.addEventListener(name, (e) => { e.preventDefault(); dropZone.classList.remove('dragover'); });
});
dropZone.addEventListener('drop', (e) => {
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
});