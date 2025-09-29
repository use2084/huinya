/**
 * Генератор отчетов по подписанию документов в РЭМД
 * Полная версия с обработкой дубликатов и улучшенным парсингом
 */

class ReportGenerator {
    constructor() {
        this.templateData = null;
        this.sourceData = null;
        this.generatedReport = null;
        this.xlsxLoaded = false;
        
        // Поддерживаемые форматы
        this.SUPPORTED_FORMATS = {
            'text/plain': ['.txt'],
            'text/csv': ['.csv'],
            'application/vnd.ms-excel': ['.xls'],
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx']
        };
        
        this.init();
    }

    async init() {
        await this.loadXLSXLibrary();
        this.setupEventListeners();
    }

    // Загрузка библиотеки Excel с кэшированием и обработкой ошибок
    async loadXLSXLibrary() {
        return new Promise((resolve, reject) => {
            if (this.xlsxLoaded || window.XLSX) {
                this.xlsxLoaded = true;
                resolve();
                return;
            }

            const script = document.createElement('script');
            script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
            script.integrity = 'sha512-r69gNR+h6YR8+5n5qV090sjvGLcBLt80OHYG6OZYBwGJpYyC5K4Fq5HIxK7oJMYOZ5yH/gBmE5FbXjVQ9OhtUQ==';
            script.crossOrigin = 'anonymous';
            script.referrerPolicy = 'no-referrer';
            
            let loadTimeout = setTimeout(() => {
                reject(new Error('Таймаут загрузки библиотеки Excel'));
            }, 10000);

            script.onload = () => {
                clearTimeout(loadTimeout);
                this.xlsxLoaded = true;
                console.log('✓ Библиотека XLSX загружена');
                resolve();
            };
            
            script.onerror = (error) => {
                clearTimeout(loadTimeout);
                reject(new Error(`Ошибка загрузки библиотеки Excel: ${error}`));
            };
            
            document.head.appendChild(script);
        });
    }

    setupEventListeners() {
        // Очистка файлов при изменении
        document.getElementById('templateFile').addEventListener('change', () => {
            this.templateData = null;
            this.updateStatus('templateStatus', 'info', 'Файл выбран, нажмите "Загрузить шаблон"');
        });

        document.getElementById('dataFile').addEventListener('change', () => {
            this.sourceData = null;
            this.updateStatus('dataStatus', 'info', 'Файл выбран, нажмите "Загрузить данные"');
        });
    }

    // Валидация файла
    validateFile(file, fileType) {
        const errors = [];
        
        // Проверка типа файла
        const fileExtension = file.name.toLowerCase().substring(file.name.lastIndexOf('.'));
        const isValidExtension = Object.values(this.SUPPORTED_FORMATS)
            .flat()
            .some(ext => fileExtension === ext);
        
        const isValidMimeType = Object.keys(this.SUPPORTED_FORMATS)
            .some(mime => file.type === mime);

        if (!isValidExtension && !isValidMimeType) {
            errors.push(`Неподдерживаемый формат: ${file.name}. Разрешены: .xlsx, .xls, .csv, .txt`);
        }

        // Проверка размера (максимум 10MB)
        const maxSize = 10 * 1024 * 1024;
        if (file.size > maxSize) {
            errors.push(`Файл слишком большой: ${(file.size / 1024 / 1024).toFixed(2)}MB. Максимум: 10MB`);
        }

        // Проверка на пустой файл
        if (file.size === 0) {
            errors.push('Файл пустой');
        }

        return {
            isValid: errors.length === 0,
            errors: errors
        };
    }

    // Создание индикатора прогресса
    createProgressIndicator(containerId) {
        const container = document.getElementById(containerId);
        const progressDiv = document.createElement('div');
        progressDiv.className = 'progress-container';
        progressDiv.innerHTML = `
            <div class="progress-info">Загрузка файла...</div>
            <div class="progress-bar">
                <div class="progress-fill" style="width: 0%"></div>
            </div>
            <div class="progress-text">0%</div>
        `;
        container.appendChild(progressDiv);
        
        return {
            update: (percentage, message = '') => {
                const fill = progressDiv.querySelector('.progress-fill');
                const text = progressDiv.querySelector('.progress-text');
                const info = progressDiv.querySelector('.progress-info');
                
                fill.style.width = `${percentage}%`;
                text.textContent = `${percentage}%`;
                if (message) info.textContent = message;
            },
            complete: (message) => {
                const info = progressDiv.querySelector('.progress-info');
                if (message) info.textContent = message;
                setTimeout(() => progressDiv.remove(), 1000);
            },
            error: (message) => {
                progressDiv.remove();
                this.updateStatus(containerId, 'error', message);
            }
        };
    }

    // Улучшенная загрузка файла с прогрессом
    async loadFileWithProgress(file, containerId, fileType) {
        return new Promise((resolve, reject) => {
            if (!this.xlsxLoaded && (file.name.includes('.xls') || file.type.includes('sheet'))) {
                reject(new Error('Библиотека Excel не загружена'));
                return;
            }

            const validation = this.validateFile(file, fileType);
            if (!validation.isValid) {
                reject(new Error(validation.errors.join('; ')));
                return;
            }

            const progress = this.createProgressIndicator(containerId);
            const reader = new FileReader();

            // Обработчики событий
            reader.onloadstart = (e) => {
                console.log(`🚀 Начало загрузки: ${file.name}`);
                progress.update(0, 'Подготовка файла...');
            };

            reader.onprogress = (e) => {
                if (e.lengthComputable) {
                    const percentLoaded = Math.round((e.loaded / e.total) * 100);
                    progress.update(percentLoaded, `Чтение файла... ${percentLoaded}%`);
                }
            };

            reader.onload = (e) => {
                console.log(`✅ Файл загружен: ${file.name}`);
                progress.update(100, 'Обработка данных...');
                
                try {
                    let result;
                    if (file.name.includes('.xlsx') || file.name.includes('.xls')) {
                        // Определяем тип файла по имени
                        const detectedFileType = file.name.toLowerCase().includes('отчет') ? 'data' : fileType;
                        result = this.parseExcelFile(e.target.result, detectedFileType);
                    } else {
                        result = this.parseTextFile(e.target.result);
                    }
                    
                    progress.complete('Файл успешно обработан');
                    resolve(result);
                } catch (error) {
                    progress.error(`Ошибка обработки: ${error.message}`);
                    reject(error);
                }
            };

            reader.onerror = (e) => {
                console.error('❌ Ошибка чтения файла:', e);
                progress.error(`Ошибка чтения файла: ${file.name}`);
                reject(new Error(`Ошибка чтения файла: ${file.name}`));
            };

            reader.onabort = (e) => {
                console.warn('⚠️ Загрузка прервана:', file.name);
                progress.error('Загрузка файла прервана');
                reject(new Error('Загрузка файла прервана'));
            };

            // Выбор метода чтения
            if (file.name.includes('.xls') || file.type.includes('sheet')) {
                progress.update(10, 'Чтение Excel файла...');
                reader.readAsArrayBuffer(file);
            } else {
                progress.update(10, 'Чтение текстового файла...');
                reader.readAsText(file, 'UTF-8');
            }
        });
    }

    // Диагностика структуры данных
    debugDataStructure(data, fileName) {
        console.log(`🔍 ДИАГНОСТИКА структуры ${fileName}:`, data);
        
        if (Array.isArray(data)) {
            console.log(`📊 Массив из ${data.length} строк`);
            
            // Покажем первые 5 непустых строк для анализа
            let shown = 0;
            for (let i = 0; i < data.length && shown < 5; i++) {
                const row = data[i];
                if (row && row.length > 0 && row.some(cell => cell !== null && cell !== undefined && cell !== '')) {
                    console.log(`Строка ${i}:`, row);
                    shown++;
                }
            }
            
            // Проанализируем структуру данных
            const sampleRow = data.find(row => row && row.length > 0 && row.some(cell => cell));
            if (sampleRow) {
                console.log(`📝 Пример структуры строки:`, sampleRow);
                console.log(`🔢 Количество колонок в примере:`, sampleRow.length);
                
                // Проанализируем типы данных в колонках
                sampleRow.forEach((cell, index) => {
                    const cellType = typeof cell;
                    console.log(`Колонка ${index}: "${cell}" (тип: ${cellType})`);
                });
            }
        }
    }

    // Парсинг Excel файла
    parseExcelFile(arrayBuffer, fileType = 'template') {
        try {
            const workbook = XLSX.read(arrayBuffer, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1 });
            
            // Диагностика структуры данных
            this.debugDataStructure(jsonData, fileType);
            
            console.log(`📊 Данные Excel (${fileType}):`, jsonData);
            return this.extractDataFromExcel(jsonData, fileType);
        } catch (error) {
            throw new Error(`Ошибка парсинга Excel: ${error.message}`);
        }
    }

    // Парсинг текстового файла
    parseTextFile(content) {
        try {
            const lines = content.split('\n').filter(line => line.trim());
            return this.extractDataFromText(lines);
        } catch (error) {
            throw new Error(`Ошибка парсинга текстового файла: ${error.message}`);
        }
    }

    // Извлечение данных из Excel с обработкой дубликатов
    extractDataFromExcel(data, fileType = 'template') {
        const result = {
            departments: [],
            employees: []
        };

        let currentDepartment = null;
        const uniqueEmployees = new Map();

        console.log(`📊 Обработка Excel данных (${fileType}):`, data);

        for (let i = 0; i < data.length; i++) {
            const row = data[i];
            if (!row || row.length === 0) continue;

            // Пропускаем полностью пустые строки
            const hasData = row.some(cell => cell !== null && cell !== undefined && cell !== '');
            if (!hasData) continue;

            const firstCell = String(row[0] || '').trim();

            // Для шаблона ищем отделения
            if (fileType === 'template' && (firstCell.includes('отделение') || firstCell.includes('Отделение'))) {
                if (currentDepartment) {
                    result.departments.push(currentDepartment);
                }
                currentDepartment = {
                    name: firstCell,
                    employees: []
                };
                console.log(`🏥 Найдено отделение: ${firstCell}`);
            }
            // Для обоих типов файлов ищем сотрудников
            else if (firstCell && firstCell !== 'Врач' && !firstCell.includes('Итого') && !firstCell.includes('Подразделение')) {
                let name = '';
                let created = 0;
                let signed = 0;

                if (fileType === 'data') {
                    // УЛУЧШЕННЫЙ ПАРСИНГ ДЛЯ ФАЙЛА С ДАННЫМИ
                    // ФИО обычно в первых колонках, числа - в следующих
                    
                    // Вариант 1: ФИО в первой колонке, числа во второй и третьей
                    if (row[0] && typeof row[0] === 'string' && row[0].trim().length > 2) {
                        name = row[0].trim();
                        created = parseInt(row[1]) || 0;
                        signed = parseInt(row[2]) || 0;
                    }
                    
                    // Вариант 2: Если не нашли в первом варианте, ищем в других колонках
                    if (!name || name.length < 2) {
                        for (let j = 0; j < Math.min(row.length, 5); j++) {
                            const cell = String(row[j] || '').trim();
                            
                            // Ищем текст, который похож на ФИО (содержит пробелы и буквы)
                            if (cell && cell.length > 3 && /[а-яА-Я]/.test(cell) && /\s/.test(cell)) {
                                name = cell;
                                // Предполагаем, что числа идут после ФИО
                                created = parseInt(row[j + 1]) || parseInt(row[j + 2]) || 0;
                                signed = parseInt(row[j + 2]) || parseInt(row[j + 3]) || 0;
                                break;
                            }
                        }
                    }
                } else {
                    // Для шаблона: стандартный парсинг
                    name = firstCell;
                    created = parseInt(row[1]) || 0;
                    signed = parseInt(row[2]) || 0;
                }

                // Проверяем, что нашли валидные данные
                if (name && name.length > 2 && (created > 0 || signed > 0)) {
                    const normalizedName = this.normalizeName(name);
                    
                    // Проверяем на дубликаты
                    if (!uniqueEmployees.has(normalizedName)) {
                        uniqueEmployees.set(normalizedName, true);
                        
                        const employee = {
                            name: name,
                            created: created,
                            signed: signed,
                            originalName: name
                        };
                        
                        if (fileType === 'template' && currentDepartment) {
                            currentDepartment.employees.push(employee);
                        }
                        result.employees.push(employee);
                        
                        console.log(`👤 ${fileType === 'data' ? 'Данные' : 'Шаблон'}: ${name} - ${created}/${signed}`);
                    }
                }
            }
            // Итоги (только для шаблона)
            else if (fileType === 'template' && firstCell.includes('Итого')) {
                if (currentDepartment) {
                    result.departments.push(currentDepartment);
                    currentDepartment = null;
                }
            }
        }

        // Добавляем последнее отделение (для шаблона)
        if (fileType === 'template' && currentDepartment) {
            result.departments.push(currentDepartment);
        }

        console.log(`✅ ${fileType === 'data' ? 'Данные' : 'Шаблон'}: извлечено ${result.employees.length} сотрудников`);
        return result;
    }

    // Извлечение данных из текста с обработкой дубликатов
    extractDataFromText(lines) {
        const result = {
            departments: [],
            employees: []
        };

        let currentDepartment = null;
        const uniqueEmployees = new Map();

        for (let i = 0; i < lines.length; i++) {
            const line = lines[i].trim();

            // Поиск отделения
            if (line.includes('Кардиологическое') && line.includes('отделение')) {
                if (currentDepartment) {
                    result.departments.push(currentDepartment);
                }
                
                let departmentName = line.replace(/\*/g, '').replace(/\|/g, '').trim();
                currentDepartment = {
                    name: departmentName,
                    employees: []
                };
            }
            // Сотрудники
            else if (currentDepartment && line.includes('|')) {
                const parts = line.split('|').filter(part => part.trim());
                
                if (parts.length >= 3) {
                    const name = parts[0].trim();
                    const created = parseInt(parts[1]);
                    const signed = parseInt(parts[2]);
                    
                    const isValidEmployee = name && 
                                          !isNaN(created) && 
                                          !name.includes('---') && 
                                          !name.includes('Итого') &&
                                          !name.includes('Врач') &&
                                          !name.includes('Заведующий');
                    
                    if (isValidEmployee) {
                        const normalizedName = this.normalizeName(name);
                        
                        // Проверяем на дубликаты
                        if (!uniqueEmployees.has(normalizedName)) {
                            uniqueEmployees.set(normalizedName, true);
                            
                            const employee = {
                                name: name,
                                created: created,
                                signed: signed,
                                originalName: name
                            };
                            currentDepartment.employees.push(employee);
                            result.employees.push(employee);
                        } else {
                            console.log(`⚠️ Дубликат сотрудника в шаблоне: ${name}`);
                        }
                    }
                }
            }
            // Итоги
            else if (line.includes('Итого по отделению:')) {
                if (currentDepartment) {
                    result.departments.push(currentDepartment);
                    currentDepartment = null;
                }
            }
        }

        if (currentDepartment) {
            result.departments.push(currentDepartment);
        }

        console.log(`📄 Извлечено ${result.employees.length} уникальных сотрудников из текста`);
        return result;
    }

    // Расширенное извлечение данных из источника с обработкой дубликатов
    extractSourceData(data) {
        const result = {};
        const processedNames = new Set();

        console.log('🔍 Начало извлечения данных из источника:', data);

        // Обработка структурированных данных
        if (data.employees && data.employees.length > 0) {
            console.log(`📊 Обработка ${data.employees.length} сотрудников из структурированных данных`);
            
            data.employees.forEach(employee => {
                if (employee.name && (employee.created > 0 || employee.signed > 0)) {
                    const normalizedName = this.normalizeName(employee.name);
                    
                    if (processedNames.has(normalizedName)) {
                        console.log(`⚠️ Пропущен дубликат: ${employee.name}`);
                        return;
                    }
                    
                    processedNames.add(normalizedName);
                    
                    const nameVariants = this.generateNameVariants(employee.name);
                    nameVariants.forEach(variant => {
                        if (!result[variant]) {
                            result[variant] = {
                                created: employee.created || 0,
                                signed: employee.signed || 0,
                                originalName: employee.name
                            };
                        }
                    });
                    
                    console.log(`✅ Добавлен: ${employee.name} - ${employee.created}/${employee.signed}`);
                }
            });
        } else {
            console.log('❌ Нет данных employees в источнике');
        }

        console.log('📋 Итоговые извлеченные данные:', result);
        console.log(`✅ Обработано уникальных записей: ${processedNames.size}`);
        
        return result;
    }

    // Улучшенная генерация вариантов имени для поиска
    generateNameVariants(fullName) {
        const variants = new Set();
        const normalized = this.normalizeName(fullName);
        variants.add(normalized);
        
        const parts = fullName.split(/\s+/).filter(p => p.trim());
        
        if (parts.length >= 2) {
            // Фамилия + Имя
            variants.add(this.normalizeName(parts[0] + ' ' + parts[1]));
            
            // Только фамилия
            variants.add(this.normalizeName(parts[0]));
            
            // Инициалы
            const initials = parts.slice(1).map(p => p[0] + '.').join('');
            variants.add(this.normalizeName(parts[0] + ' ' + initials));
            
            // Разные перестановки
            if (parts.length === 3) {
                variants.add(this.normalizeName(parts[1] + ' ' + parts[0] + ' ' + parts[2]));
                variants.add(this.normalizeName(parts[2] + ' ' + parts[0]));
                variants.add(this.normalizeName(parts[0] + ' ' + parts[1].charAt(0) + '.' + parts[2].charAt(0) + '.'));
            }
            
            // Обратный порядок
            variants.add(this.normalizeName(parts[1] + ' ' + parts[0]));
        }
        
        return Array.from(variants);
    }

    // Улучшенный поиск данных сотрудника с расширенной логикой
    findEmployeeData(employeeName, sourceData) {
        const searchVariants = this.generateNameVariants(employeeName);
        
        // Точное совпадение
        for (const variant of searchVariants) {
            if (sourceData[variant]) {
                console.log('✅ Точное совпадение:', employeeName, '->', sourceData[variant].originalName);
                return sourceData[variant];
            }
        }
        
        // Частичное совпадение
        for (const variant of searchVariants) {
            for (const [key, value] of Object.entries(sourceData)) {
                if (key.includes(variant) || variant.includes(key)) {
                    console.log('⚠️ Частичное совпадение:', employeeName, '->', value.originalName);
                    return value;
                }
            }
        }
        
        // Нечеткий поиск
        const threshold = 0.7;
        let bestMatch = null;
        let bestSimilarity = 0;
        
        for (const variant of searchVariants) {
            for (const [key, value] of Object.entries(sourceData)) {
                const similarity = this.calculateSimilarity(variant, key);
                if (similarity >= threshold && similarity > bestSimilarity) {
                    bestSimilarity = similarity;
                    bestMatch = value;
                }
            }
        }
        
        if (bestMatch) {
            console.log(`🔍 Нечеткое совпадение (${(bestSimilarity * 100).toFixed(1)}%):`, employeeName, '->', bestMatch.originalName);
            return bestMatch;
        }
        
        console.log('❌ Не найдено:', employeeName);
        return null;
    }

    // Метод для нечеткого сравнения строк
    calculateSimilarity(str1, str2) {
        const maxLen = Math.max(str1.length, str2.length);
        const minLen = Math.min(str1.length, str2.length);
        const matches = this.longestCommonSubstring(str1, str2);
        return matches / maxLen;
    }

    // Поиск самой длинной общей подстроки
    longestCommonSubstring(str1, str2) {
        const m = str1.length;
        const n = str2.length;
        const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
        let maxLen = 0;

        for (let i = 1; i <= m; i++) {
            for (let j = 1; j <= n; j++) {
                if (str1[i - 1] === str2[j - 1]) {
                    dp[i][j] = dp[i - 1][j - 1] + 1;
                    maxLen = Math.max(maxLen, dp[i][j]);
                }
            }
        }

        return maxLen;
    }

    // Улучшенная нормализация имени
    normalizeName(name) {
        return name
            .toLowerCase()
            .replace(/ё/g, 'е')
            .replace(/[^а-яa-z0-9]/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
    }

    // Обновление статуса
    updateStatus(elementId, type, message) {
        const element = document.getElementById(elementId);
        const className = type === 'error' ? 'error' : 
                         type === 'success' ? 'success' : 'info';
        element.innerHTML = `<div class="${className}">${message}</div>`;
    }

    // Основные методы загрузки
    async loadTemplate() {
        const fileInput = document.getElementById('templateFile');
        if (!fileInput.files[0]) {
            this.updateStatus('templateStatus', 'error', 'Пожалуйста, выберите файл шаблона');
            return;
        }

        try {
            this.templateData = await this.loadFileWithProgress(
                fileInput.files[0], 
                'templateStatus', 
                'template'
            );
            
            this.updateStatus(
                'templateStatus', 
                'success', 
                `Шаблон загружен: ${fileInput.files[0].name}<br>Отделений: ${this.templateData.departments?.length || 0}<br>Сотрудников: ${this.templateData.employees?.length || 0}`
            );
            this.checkReadyState();
        } catch (error) {
            console.error('Ошибка загрузки шаблона:', error);
            this.templateData = null;
        }
    }

    async loadData() {
        const fileInput = document.getElementById('dataFile');
        if (!fileInput.files[0]) {
            this.updateStatus('dataStatus', 'error', 'Пожалуйста, выберите файл с данными');
            return;
        }

        try {
            const rawData = await this.loadFileWithProgress(
                fileInput.files[0], 
                'dataStatus', 
                'data'
            );
            
            this.sourceData = this.extractSourceData(rawData);
            
            this.updateStatus(
                'dataStatus', 
                'success', 
                `Данные загружены: ${fileInput.files[0].name}<br>Записей: ${Object.keys(this.sourceData).length}`
            );
            this.checkReadyState();
        } catch (error) {
            console.error('Ошибка загрузки данных:', error);
            this.sourceData = null;
        }
    }

    checkReadyState() {
        const generateBtn = document.getElementById('generateBtn');
        generateBtn.disabled = !(this.templateData && this.sourceData);
    }

    // Генерация отчета с улучшенной обработкой дубликатов
    async generateReport() {
        if (!this.templateData || !this.sourceData) {
            alert('Пожалуйста, загрузите оба файла');
            return;
        }

        console.log('=== ДИАГНОСТИКА СОПОСТАВЛЕНИЯ ===');
        console.log('Исходные данные (без дубликатов):', this.sourceData);
        console.log('Шаблон (без дубликатов):', this.templateData);
        console.log(`📊 Уникальных записей в исходных данных: ${Object.keys(this.sourceData).length}`);
        console.log(`📊 Сотрудников в шаблоне: ${this.templateData.employees?.length || 0}`);

        const report = {
            title: 'Анализ подписания СЭМД "Эпикриз в стационаре выписной"',
            period: 'Период: 01/01/2025 - 25/09/2025',
            departments: [],
            statistics: {
                totalEmployees: 0,
                matchedEmployees: 0,
                exactMatches: 0,
                partialMatches: 0,
                fuzzyMatches: 0,
                matchPercentage: '0%'
            }
        };

        let allEmployees = 0;
        let matchedEmployees = 0;
        let exactMatches = 0;
        let partialMatches = 0;
        let fuzzyMatches = 0;

        // Обработка отделений и сотрудников
        for (const department of this.templateData.departments || []) {
            const deptReport = {
                name: department.name,
                employees: [],
                totalCreated: 0,
                totalSigned: 0
            };

            for (const employee of department.employees || []) {
                allEmployees++;
                const employeeData = this.findEmployeeData(employee.name, this.sourceData);

                let created = employee.created;
                let signed = employee.signed;
                let status = 'из шаблона';
                let matchType = 'не найдено';

                if (employeeData) {
                    // Используем данные из sourceData (первое найденное значение)
                    created = employeeData.created;
                    signed = employeeData.signed;
                    matchedEmployees++;
                    
                    // Определяем тип совпадения для статистики
                    const searchVariants = this.generateNameVariants(employee.name);
                    let matchFound = false;
                    
                    // Проверяем точное совпадение
                    for (const variant of searchVariants) {
                        if (this.sourceData[variant]) {
                            exactMatches++;
                            matchType = 'точное';
                            matchFound = true;
                            break;
                        }
                    }
                    
                    if (!matchFound) {
                        // Проверяем частичное совпадение
                        for (const variant of searchVariants) {
                            for (const key of Object.keys(this.sourceData)) {
                                if (key.includes(variant) || variant.includes(key)) {
                                    partialMatches++;
                                    matchType = 'частичное';
                                    matchFound = true;
                                    break;
                                }
                            }
                            if (matchFound) break;
                        }
                    }
                    
                    if (!matchFound) {
                        fuzzyMatches++;
                        matchType = 'нечеткое';
                    }
                    
                    status = `обновлено (${matchType})`;
                }

                const percentage = created > 0 ? ((signed / created) * 100).toFixed(1) + '%' : '0%';

                deptReport.employees.push({
                    name: employee.originalName,
                    created: created,
                    signed: signed,
                    percentage: percentage,
                    status: status
                });

                deptReport.totalCreated += created;
                deptReport.totalSigned += signed;
            }

            deptReport.totalPercentage = deptReport.totalCreated > 0 ? 
                ((deptReport.totalSigned / deptReport.totalCreated) * 100).toFixed(1) + '%' : '0%';

            report.departments.push(deptReport);
        }

        report.statistics = {
            totalEmployees: allEmployees,
            matchedEmployees: matchedEmployees,
            exactMatches: exactMatches,
            partialMatches: partialMatches,
            fuzzyMatches: fuzzyMatches,
            matchPercentage: allEmployees > 0 ? ((matchedEmployees / allEmployees) * 100).toFixed(1) + '%' : '0%'
        };

        this.generatedReport = report;
        this.displayReport(report);

        // Активация кнопки экспорта
        document.getElementById('excelBtn').disabled = false;
        document.getElementById('csvBtn').disabled = false;

        console.log('=== РЕЗУЛЬТАТЫ СОПОСТАВЛЕНИЯ ===');
        console.log(`Сопоставлено: ${matchedEmployees}/${allEmployees} (${report.statistics.matchPercentage})`);
        console.log(`Точные: ${exactMatches}, Частичные: ${partialMatches}, Нечеткие: ${fuzzyMatches}`);

        alert(`📊 Отчет готов!\nСопоставлено: ${matchedEmployees}/${allEmployees} (${report.statistics.matchPercentage})\nТочные: ${exactMatches}, Частичные: ${partialMatches}, Нечеткие: ${fuzzyMatches}`);
    }

    displayReport(report) {
        let html = `
            <h2>${report.title}</h2>
            <p><strong>${report.period}</strong></p>
        `;

        for (const dept of report.departments) {
            html += `<h3 class="department-title">${dept.name}</h3>`;
            html += `<table>`;
            html += `<thead><tr><th>Врач</th><th>Создано</th><th>Подписано</th><th>Доля</th><th>Статус</th></tr></thead>`;
            html += `<tbody>`;

            for (const emp of dept.employees) {
                let rowClass = 'not-found';
                if (emp.status.includes('обновлено')) {
                    if (emp.status.includes('точное')) rowClass = 'found-exact';
                    else if (emp.status.includes('частичное')) rowClass = 'found-partial';
                    else if (emp.status.includes('нечеткое')) rowClass = 'found-fuzzy';
                }
                
                html += `<tr class="${rowClass}">`;
                html += `<td>${emp.name}</td>`;
                html += `<td>${emp.created}</td>`;
                html += `<td>${emp.signed}</td>`;
                html += `<td>${emp.percentage}</td>`;
                html += `<td>${emp.status}</td>`;
                html += `</tr>`;
            }

            html += `<tr class="department-total">`;
            html += `<td><strong>Итого по отделению:</strong></td>`;
            html += `<td><strong>${dept.totalCreated}</strong></td>`;
            html += `<td><strong>${dept.totalSigned}</strong></td>`;
            html += `<td><strong>${dept.totalPercentage}</strong></td>`;
            html += `<td></td>`;
            html += `</tr>`;
            html += `</tbody></table><br>`;
        }

        html += `<div class="match-statistics">`;
        html += `<strong>Статистика сопоставления:</strong><br>`;
        html += `Найдено: ${report.statistics.matchedEmployees} из ${report.statistics.totalEmployees} (${report.statistics.matchPercentage})<br>`;
        html += `Точные: ${report.statistics.exactMatches}, Частичные: ${report.statistics.partialMatches}, Нечеткие: ${report.statistics.fuzzyMatches}`;
        html += `</div>`;

        document.getElementById('reportResult').innerHTML = html;
    }

    // Экспорт в Excel
    async exportToExcel() {
        if (!this.generatedReport) {
            alert('Сначала сформируйте отчет');
            return;
        }

        try {
            if (!this.xlsxLoaded) {
                await this.loadXLSXLibrary();
            }

            const excelData = [
                [this.generatedReport.title],
                [this.generatedReport.period],
                [],
                ['Отделение', 'Врач', 'Создано документов', 'Подписано документов', 'Доля подписания', 'Статус данных']
            ];

            for (const dept of this.generatedReport.departments) {
                excelData.push([dept.name, '', '', '', '', '']);

                for (const emp of dept.employees) {
                    excelData.push([
                        '',
                        emp.name,
                        emp.created,
                        emp.signed,
                        emp.percentage,
                        emp.status
                    ]);
                }

                excelData.push([
                    '',
                    'ИТОГО ПО ОТДЕЛЕНИЮ:',
                    dept.totalCreated,
                    dept.totalSigned,
                    dept.totalPercentage,
                    ''
                ]);

                excelData.push(['', '', '', '', '', '']);
            }

            excelData.push(['СТАТИСТИКА СОПОСТАВЛЕНИЯ:', '', '', '', '', '']);
            excelData.push([
                `Найдено совпадений: ${this.generatedReport.statistics.matchedEmployees} из ${this.generatedReport.statistics.totalEmployees} (${this.generatedReport.statistics.matchPercentage})`,
                '', '', '', '', ''
            ]);

            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(excelData);

            const colWidths = [
                { wch: 30 },
                { wch: 25 },
                { wch: 15 },               
                { wch: 15 },
                { wch: 15 },
                { wch: 25 }
            ];
            ws['!cols'] = colWidths;

            XLSX.utils.book_append_sheet(wb, ws, 'Отчет по подписанию');

            const fileName = `Отчет_подписание_${new Date().toLocaleDateString('ru-RU')}.xlsx`;
            XLSX.writeFile(wb, fileName);

        } catch (error) {
            console.error('❌ Ошибка экспорта в Excel:', error);
            alert('Ошибка при экспорте в Excel: ' + error.message);
        }
    }

    // Экспорт в CSV
    exportToCSV() {
        if (!this.generatedReport) return;
        
        let csvContent = 'Отделение;Врач;Создано;Подписано;Доля;Статус\n';
        
        for (const dept of this.generatedReport.departments) {
            for (const emp of dept.employees) {
                csvContent += `"${dept.name}";"${emp.name}";${emp.created};${emp.signed};"${emp.percentage}";"${emp.status}"\n`;
            }
        }
        
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = `отчет_${new Date().toLocaleDateString('ru-RU')}.csv`;
        link.click();
    }
}

// Инициализация при загрузке страницы
let reportGenerator;

document.addEventListener('DOMContentLoaded', function() {
    reportGenerator = new ReportGenerator();
});

// Глобальные функции для HTML
function loadTemplate() {
    reportGenerator.loadTemplate();
}

function loadData() {
    reportGenerator.loadData();
}

function generateReport() {
    reportGenerator.generateReport();
}

function exportToExcel() {
    reportGenerator.exportToExcel();
}

function exportToCSV() {
    reportGenerator.exportToCSV();
}