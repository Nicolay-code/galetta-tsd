document.addEventListener('DOMContentLoaded', () => {
    // ---- Состояние приложения ----
    let inventoryData = [];
    let currentEditIndex = -1;
    let originalFileName = 'результат_инвентаризации';
    let selectedStoreName = '';
    let hasUnsavedChanges = false;

    // ---- DOM Элементы ----
    const triggerFileBtn = document.getElementById('triggerFileBtn');
    const fileInput = document.getElementById('fileInput');
    const storeSelect = document.getElementById('storeSelect');
    const startScreen = document.getElementById('startScreen');
    const listScreen = document.getElementById('listScreen');
    const exportBtn = document.getElementById('exportBtn');
    const loader = document.getElementById('loader');
    
    // Новые элементы фильтров и прогресса
    const searchInput = document.getElementById('searchInput');
    const unfilledFilter = document.getElementById('unfilledFilter');
    const progressBar = document.getElementById('progressBar');
    const progressText = document.getElementById('progressText');
    const progressPercent = document.getElementById('progressPercent');

    // Привязываем события
    if(searchInput) searchInput.addEventListener('input', renderList);
    if(unfilledFilter) unfilledFilter.addEventListener('change', renderList);
    
    // Элементы Numpad
    const numpadModal = document.getElementById('numpadModal');
    const numpadContainer = document.getElementById('numpadContainer');
    const numpadDisplay = document.getElementById('numpadDisplay');
    const numpadItemName = document.getElementById('numpadItemName');
    const numpadCloseBtn = document.getElementById('numpadCloseBtn');
    const numpadClearBtn = document.getElementById('numpadClear');
    const numpadOkBtn = document.getElementById('numpadOk');
    const numpadKeys = document.querySelectorAll('.numpad-key');
    
    // Элементы модалки экспорта
    const exportNameModal = document.getElementById('exportNameModal');
    const exportNameContainer = document.getElementById('exportNameContainer');
    const exportNameInput = document.getElementById('exportNameInput');
    const exportNameCancel = document.getElementById('exportNameCancel');
    const exportNameOk = document.getElementById('exportNameOk');

    const toastEl = document.getElementById('toast');

    // ---- UI Функции ----
    function showToast(msg, duration = 3000) {
        toastEl.textContent = msg;
        toastEl.classList.remove('opacity-0', 'translate-y-[-20px]');
        
        setTimeout(() => {
            toastEl.classList.add('opacity-0', 'translate-y-[-20px]');
        }, duration);
    }

    function toggleLoader(show) {
        if(show) loader.classList.remove('hidden');
        else loader.classList.add('hidden');
    }

    // Сохранение состояния в локальную память
    function saveState() {
        if (inventoryData.length > 0) {
            hasUnsavedChanges = true;
            localStorage.setItem('inventorySession', JSON.stringify({
                fileName: originalFileName,
                store: selectedStoreName,
                data: inventoryData
            }));
        }
    }

    // Загрузка незаконченной сессии
    const savedSessionStr = localStorage.getItem('inventorySession');
    if (savedSessionStr) {
        try {
            const savedSession = JSON.parse(savedSessionStr);
            if (savedSession && savedSession.data && savedSession.data.length > 0) {
                const restoreModal = document.getElementById('restoreModal');
                const restoreContainer = document.getElementById('restoreContainer');
                const restoreModalText = document.getElementById('restoreModalText');
                const restoreYesBtn = document.getElementById('restoreYesBtn');
                const restoreNoBtn = document.getElementById('restoreNoBtn');

                const hideRestoreModal = () => {
                    restoreModal.classList.add('opacity-0');
                    restoreContainer.classList.add('scale-95');
                    setTimeout(() => restoreModal.classList.add('hidden'), 300);
                };

                if (restoreModalText) {
                    restoreModalText.textContent = `Найдена незаконченная инвентаризация (Магазин: ${savedSession.store || 'Неизвестен'}). Продолжить?`;
                }

                restoreModal.classList.remove('hidden');
                requestAnimationFrame(() => {
                    restoreModal.classList.remove('opacity-0');
                    restoreContainer.classList.remove('scale-95');
                });

                restoreYesBtn.onclick = () => {
                    inventoryData = savedSession.data;
                    originalFileName = savedSession.fileName || 'результат_инвентаризации';
                    selectedStoreName = savedSession.store || '';
                    if (selectedStoreName && storeSelect) storeSelect.value = selectedStoreName;
                    
                    renderList();
                    startScreen.classList.add('hidden');
                    listScreen.classList.remove('hidden');
                    exportBtn.classList.remove('hidden');
                    hasUnsavedChanges = true;
                    
                    hideRestoreModal();
                    showToast("Данные восстановлены!");
                };

                restoreNoBtn.onclick = () => {
                    localStorage.removeItem('inventorySession');
                    hideRestoreModal();
                };
            }
        } catch(e) {
            console.error("Ошибка при чтении сессии:", e);
            localStorage.removeItem('inventorySession');
        }
    }

    // Защита от случайного закрытия вкладки
    window.addEventListener('beforeunload', (e) => {
        if (hasUnsavedChanges) {
            e.preventDefault();
            e.returnValue = ''; // Требуется для показа стандартного окна браузера
            return '';
        }
    });

    // ---- Логика загрузки файла ----
    triggerFileBtn.addEventListener('click', () => {
        const store = storeSelect.value;
        if (!store) {
            showToast("⚠️ Сначала выберите магазин!");
            return;
        }
        selectedStoreName = store;
        fileInput.click();
    });

    fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (!file) return;

        toggleLoader(true);
        originalFileName = file.name.split('.').slice(0, -1).join('.') || 'inventory';

        const reader = new FileReader();
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                // Читаем массив байт в книгу Excel/CSV
                const workbook = XLSX.read(data, {type: 'array'});
                
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // Переводим в JSON массив. defval нужен для пустых ячеек
                const json = XLSX.utils.sheet_to_json(worksheet, {defval: ""});
                
                if (json.length === 0) {
                    showToast("Файл пуст или имеет неверный формат!");
                    toggleLoader(false);
                    return;
                }

                // Маппинг колонок: пытаемся найти нужные данные
                inventoryData = json.map(row => {
                    const keys = Object.keys(row);
                    const findKey = (keywords) => keys.find(k => keywords.some(kw => k.toLowerCase().includes(kw)));
                    
                    const skuKey = findKey(['артикул', 'sku', 'код']);
                    const nameKey = findKey(['номенклатура', 'наименование', 'название', 'имя', 'товар']);
                    const categoryKey = findKey(['подгруппа', 'категория', 'группа']);
                    const boxKey = findKey(['коробке', 'штук в коробке', 'в коробке']);
                    const unitKey = findKey(['шт_кг', 'шт', 'кг', 'ед', 'изм']);
                    const expectedKey = findKey(['учет', 'остаток', 'план', 'учетный']);
                    const actualKey = findKey(['количество шт/кг', 'количество', 'факт']);

                    const parseNum = (val) => {
                        if (val === undefined || val === null || val === '') return null;
                        const parsed = parseFloat(String(val).replace(',', '.'));
                        return isNaN(parsed) ? null : parsed;
                    };

                    return {
                        sku: skuKey ? row[skuKey] : 'Без кода',
                        name: nameKey ? row[nameKey] : 'Неизвестный товар',
                        category: categoryKey ? row[categoryKey] : '',
                        boxCount: boxKey ? row[boxKey] : '',
                        unit: unitKey ? row[unitKey] : 'шт',
                        expected: expectedKey ? parseNum(row[expectedKey]) : null,
                        actual: actualKey ? parseNum(row[actualKey]) : null,
                        originalRow: row // Сохраняем исходную строку для экспорта
                    };
                });

                renderList();
                saveState(); // Сохраняем начальное состояние
                
                startScreen.classList.add('hidden');
                listScreen.classList.remove('hidden');
                exportBtn.classList.remove('hidden');
                showToast(`Успешно загружено ${inventoryData.length} позиций`);
            } catch (err) {
                console.error(err);
                showToast("Ошибка при обработке файла");
            } finally {
                toggleLoader(false);
                fileInput.value = ''; // Сбрасываем input
            }
        };
        reader.onerror = () => {
            showToast("Ошибка чтения файла браузером");
            toggleLoader(false);
        };
        reader.readAsArrayBuffer(file);
    });

    const cardsContainer = document.getElementById('cardsContainer'); // Находим контейнер карточек

    // ---- Рендер списка товаров ----
    function renderList() {
        cardsContainer.innerHTML = '';
        const fragment = document.createDocumentFragment();

        const q = searchInput ? searchInput.value.toLowerCase().trim() : '';
        const onlyUnfilled = unfilledFilter ? unfilledFilter.checked : false;

        let filledCount = 0;
        const totalCount = inventoryData.length;

        inventoryData.forEach((item, index) => {
            const isCounted = item.actual !== null;
            if (isCounted) filledCount++;

            // Применяем фильтры
            if (onlyUnfilled && isCounted) return;
            if (q && !item.name.toLowerCase().includes(q)) return;

            const hasExpected = item.expected !== null;
            // Цветовая кодировка: ярко зеленая/желтая при заполнении
            const cardColor = isCounted 
                ? (hasExpected && item.actual !== item.expected ? 'bg-amber-100 border-amber-400 shadow-sm' : 'bg-green-100 border-green-500 shadow-sm')
                : 'bg-white border-gray-200 shadow-sm';
            
            const expectedText = hasExpected ? item.expected : '?';
            const displayVal = isCounted ? item.actual : 'Ввод...';

            // Иконка статуса
            let statusIcon = '';
            if (isCounted) {
                if (hasExpected && item.actual !== item.expected) {
                    statusIcon = `<svg class="w-5 h-5 text-amber-500 inline-block mr-1 align-text-bottom" fill="currentColor" viewBox="0 0 20 20"><path fill-rule="evenodd" d="M8.257 3.099c.765-1.36 2.722-1.36 3.486 0l5.58 9.92c.75 1.334-.213 2.98-1.742 2.98H4.42c-1.53 0-2.493-1.646-1.743-2.98l5.58-9.92zM11 13a1 1 0 11-2 0 1 1 0 012 0zm-1-8a1 1 0 00-1 1v3a1 1 0 002 0V6a1 1 0 00-1-1z" clip-rule="evenodd"></path></svg>`;
                } else {
                    statusIcon = `<svg class="w-5 h-5 text-green-500 inline-block mr-1 align-text-bottom" fill="currentColor" viewBox="0 0 20 20"><path fill-rule="evenodd" d="M10 18a8 8 0 100-16 8 8 0 000 16zm3.707-9.293a1 1 0 00-1.414-1.414L9 10.586 7.707 9.293a1 1 0 00-1.414 1.414l2 2a1 1 0 001.414 0l4-4z" clip-rule="evenodd"></path></svg>`;
                }
            }

            const card = document.createElement('div');
            card.className = `border rounded-[1.25rem] p-4 ${cardColor} transition-colors duration-200 mb-3`;
            
            card.innerHTML = `
                <div class="flex justify-between items-start mb-3">
                    <div class="flex-1 pr-3 overflow-hidden">
                        ${item.category ? `<div class="text-[10px] font-bold text-blue-600 mb-1 uppercase tracking-wider truncate">${item.category}</div>` : ''}
                        <h4 class="font-bold text-gray-800 text-[16px] leading-tight mb-1 truncate whitespace-normal line-clamp-2">${statusIcon}${item.name}</h4>
                    </div>
                    ${hasExpected ? `
                    <div class="text-right shrink-0 bg-white/60 rounded-xl p-2 border border-slate-200 shadow-sm">
                        <span class="block text-[9px] font-bold text-gray-400 uppercase tracking-wide">Учет</span>
                        <div class="font-bold text-gray-800 text-lg">~${expectedText}</div>
                    </div>
                    ` : ''}
                </div>
                
                <div class="flex items-center justify-between gap-2 p-1">
                    <button class="btn-minus shrink-0 bg-[#e0efdb] hover:bg-[#d0e5ca] active:bg-[#c0dbc3] text-[#4d7045] font-bold w-16 h-14 rounded-2xl text-[1rem] flex items-center justify-center transition border border-[#d2eacb]" data-idx="${index}">
                        [ -1 ]
                    </button>
                    <button class="btn-input flex-1 bg-white border border-[#d2eacb] hover:border-green-400 active:bg-slate-50 text-gray-800 font-bold h-14 rounded-2xl text-[1.2rem] tracking-wider transition outline-none text-center truncate shadow-sm" data-idx="${index}">
                        [ <span class="${isCounted ? 'text-black' : 'text-gray-400'}">${displayVal}</span> ]
                    </button>
                    <button class="btn-plus shrink-0 bg-[#e0efdb] hover:bg-[#d0e5ca] active:bg-[#c0dbc3] text-[#4d7045] font-bold w-16 h-14 rounded-2xl text-[1rem] flex items-center justify-center transition border border-[#d2eacb]" data-idx="${index}">
                        [ +1 ]
                    </button>
                </div>
            `;
            fragment.appendChild(card);
        });
        
        cardsContainer.appendChild(fragment);

        // Обновляем прогресс бар
        if (progressBar && progressText && progressPercent && totalCount > 0) {
            const pct = Math.round((filledCount / totalCount) * 100);
            progressBar.style.width = `${pct}%`;
            progressText.textContent = `${filledCount} / ${totalCount}`;
            progressPercent.textContent = pct;
        }

        // Назначаем обработчики (делегирование событий можно было бы, но для малых списков так тоже отлично)
        listScreen.querySelectorAll('.btn-minus').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(e.currentTarget.dataset.idx);
                updateItemQuantity(idx, -1);
            });
        });
        listScreen.querySelectorAll('.btn-plus').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(e.currentTarget.dataset.idx);
                updateItemQuantity(idx, 1);
            });
        });
        listScreen.querySelectorAll('.btn-input').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(e.currentTarget.dataset.idx);
                openNumpad(idx);
            });
        });
    }

    // Быстрые инкременты
    function updateItemQuantity(idx, delta) {
        let current = inventoryData[idx].actual;
        if (current === null) {
            current = inventoryData[idx].expected !== null ? inventoryData[idx].expected : 0; // Если не считали, отталкиваемся от плана или 0
        }
        let newValue = current + delta;
        if (newValue < 0) newValue = 0;
        
        inventoryData[idx].actual = newValue;
        inventoryData[idx].lastUpdated = new Date().toLocaleString('ru-RU'); // Запоминаем время
        renderList();
        saveState(); // Сохраняем при изменении
    }

    // ---- Логика Numpad (Виртуальной клавиатуры) ----
    function openNumpad(idx) {
        currentEditIndex = idx;
        const item = inventoryData[idx];
        
        numpadItemName.textContent = item.name;
        
        let startVal = item.actual !== null ? item.actual.toString() : ''; // Если не вводили, оставляем пустым
        numpadDisplay.textContent = startVal;
        
        // Анимация открытия
        numpadModal.classList.remove('hidden');
        // Небольшая задержка для применения display: flex перед opacity
        requestAnimationFrame(() => {
            numpadModal.classList.remove('opacity-0');
            numpadContainer.classList.remove('translate-y-full');
        });
    }

    function closeNumpad() {
        numpadModal.classList.add('opacity-0');
        numpadContainer.classList.add('translate-y-full');
        
        setTimeout(() => {
            numpadModal.classList.add('hidden');
            currentEditIndex = -1;
        }, 300); // время CSS транзишена
    }

    numpadCloseBtn.addEventListener('click', closeNumpad);
    
    // Закрытие по клику в подложку
    numpadModal.addEventListener('click', (e) => {
        if (e.target === numpadModal) closeNumpad();
    });

    // Нажатие на цифры
    numpadKeys.forEach(key => {
        key.addEventListener('click', (e) => {
            const val = e.currentTarget.dataset.val;
            // Лимит длины
            if (numpadDisplay.textContent.length < 5) {
                numpadDisplay.textContent += val;
            }
        });
    });

    // Стерание (Backspace)
    numpadClearBtn.addEventListener('click', () => {
        const current = numpadDisplay.textContent;
        numpadDisplay.textContent = current.slice(0, -1);
    });

    // Присвоение результата
    numpadOkBtn.addEventListener('click', () => {
        if (currentEditIndex > -1) {
            const val = numpadDisplay.textContent;
            inventoryData[currentEditIndex].actual = val === '' ? null : parseInt(val, 10);
            if(val !== '') {
                inventoryData[currentEditIndex].lastUpdated = new Date().toLocaleString('ru-RU');
            } else {
                inventoryData[currentEditIndex].lastUpdated = null;
            }
            renderList();
            saveState(); // Сохраняем при новом вводе
        }
        closeNumpad();
    });

    // ---- Выгрузка результата ----
    exportBtn.addEventListener('click', () => {
        if (inventoryData.length === 0) return;

        const now = new Date();
        const yyyy = now.getFullYear();
        const mm = String(now.getMonth() + 1).padStart(2, '0');
        const dd = String(now.getDate()).padStart(2, '0');
        const defaultFileName = `остатки Галетта ${selectedStoreName} ${dd}.${mm}.${yyyy}.xlsx`;
        
        // Показываем кастомную HTML-модалку вместо блокирующего prompt, 
        // чтобы сохранить "user gesture" токен для navigator.share
        exportNameInput.value = defaultFileName;
        exportNameModal.classList.remove('hidden');
        
        requestAnimationFrame(() => {
            exportNameModal.classList.remove('opacity-0');
            exportNameContainer.classList.remove('scale-95');
        });
        
        setTimeout(() => exportNameInput.focus(), 100);
    });

    function closeExportModal() {
        exportNameModal.classList.add('opacity-0');
        exportNameContainer.classList.add('scale-95');
        setTimeout(() => {
            exportNameModal.classList.add('hidden');
        }, 300);
    }

    exportNameCancel.addEventListener('click', closeExportModal);
    exportNameModal.addEventListener('click', (e) => {
        if (e.target === exportNameModal) closeExportModal();
    });

    exportNameOk.addEventListener('click', () => {
        let customName = exportNameInput.value.trim();
        if (!customName) return;
        if (!customName.endsWith('.xlsx')) customName += '.xlsx';
        
        closeExportModal();

        try {
            const exportData = inventoryData.map(item => {
                const row = { ...item.originalRow };
                const actualKey = Object.keys(row).find(k => k.toLowerCase().includes('количество шт/кг')) || 'Количество шт/кг';
                row[actualKey] = item.actual !== null ? item.actual : '';
                row['Магазин'] = selectedStoreName; // Добавляем колонку магазина
                row['Время пересчета'] = item.lastUpdated || ''; // Записываем точное время
                return row;
            });

            const ws = XLSX.utils.json_to_sheet(exportData);
            const colWidths = [];
            if (exportData.length > 0) {
                Object.keys(exportData[0]).forEach(key => {
                    let max = key.length;
                    exportData.forEach(row => {
                        if (row[key] && String(row[key]).length > max) max = String(row[key]).length;
                    });
                    colWidths.push({wch: Math.min(max + 2, 50)});
                });
                ws['!cols'] = colWidths;
            }

            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Итоги_Пересчета");
            const wbout = XLSX.write(wb, {bookType: 'xlsx', type: 'array'});
            const blob = new Blob([wbout], {type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
            const url = URL.createObjectURL(blob);
            
            const a = document.createElement("a");
            a.style.display = 'none';
            a.href = url;
            a.download = customName;
            document.body.appendChild(a);
            
            // Инициируем скачивание
            a.click();
            
            // КРИТИЧНО ДЛЯ SAFARI: 
            // Не зачищаем ссылку сразу (revokeObjectURL), иначе Safari оборвет скачивание файла
            setTimeout(() => {
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }, 2000);

            hasUnsavedChanges = false;
            showToast("Файл передан на скачивание...");
        } catch (error) {
            console.error(error);
            alert("Ошибка при выгрузке: " + error.message);
        }
    });
});
