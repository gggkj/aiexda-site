document.addEventListener('DOMContentLoaded', function() {
    // 全局变量
    let originalData = [];
    let cleanedData = [];
    let selectedVariables = [];
    let dataType = 'crossSection';
    
    // DOM元素
    const fileInput = document.getElementById('fileInput');
    const uploadBtn = document.getElementById('uploadBtn');
    const fileInfo = document.getElementById('fileInfo');
    const detectionResult = document.getElementById('detectionResult');
    const variableList = document.getElementById('variableList');
    const selectAllVars = document.getElementById('selectAllVars');
    const deselectAllVars = document.getElementById('deselectAllVars');
    const executeCleaning = document.getElementById('executeCleaning');
    const resultStats = document.getElementById('resultStats');
    const resultPreview = document.getElementById('resultPreview');
    const exportExcel = document.getElementById('exportExcel');
    const exportCSV = document.getElementById('exportCSV');
    const globalExportExcel = document.getElementById('globalExportExcel');
    const globalExportCSV = document.getElementById('globalExportCSV');
    const loadingOverlay = document.getElementById('loadingOverlay');
    
    // 标签和面板
    const tabs = document.querySelectorAll('.tab');
    const tabPanels = document.querySelectorAll('.tab-panel');
    
    // 数据类型单选按钮
    const dataTypeRadios = document.querySelectorAll('input[name="dataType"]');
    
    // 配置元素
    const panelConfig = document.getElementById('panelConfig');
    const pivotConfig = document.getElementById('pivotConfig');
    const wideToLongConfig = document.getElementById('wideToLongConfig');
    
    // 清洗选项
    const removeDuplicates = document.getElementById('removeDuplicates');
    const removeMissing = document.getElementById('removeMissing');
    const fillMissing = document.getElementById('fillMissing');
    const fillMethod = document.getElementById('fillMethod');
    const trimSpaces = document.getElementById('trimSpaces');
    const cleanText = document.getElementById('cleanText');
    const normalizeDates = document.getElementById('normalizeDates');
    const dateFormat = document.getElementById('dateFormat');
    const winsorize = document.getElementById('winsorize');
    const lowerBound = document.getElementById('lowerBound');
    const upperBound = document.getElementById('upperBound');
    const removeOutliers = document.getElementById('removeOutliers');
    const outlierMethod = document.getElementById('outlierMethod');
    const normalizeValues = document.getElementById('normalizeValues');
    const standardizeValues = document.getElementById('standardizeValues');
    const lowercase = document.getElementById('lowercase');
    const uppercase = document.getElementById('uppercase');
    const titlecase = document.getElementById('titlecase');
    
    // 选项显示/隐藏逻辑
    fillMissing.addEventListener('change', function() {
        document.querySelector('.fill-options').style.display = this.checked ? 'block' : 'none';
    });
    
    normalizeDates.addEventListener('change', function() {
        document.querySelector('.date-options').style.display = this.checked ? 'block' : 'none';
    });
    
    winsorize.addEventListener('change', function() {
        document.querySelector('.winsorize-options').style.display = this.checked ? 'block' : 'none';
    });
    
    removeOutliers.addEventListener('change', function() {
        document.querySelector('.outlier-options').style.display = this.checked ? 'block' : 'none';
    });
    
    // 标签导航切换
    tabs.forEach(tab => {
        tab.addEventListener('click', function() {
            const tabId = this.dataset.tab;
            
            // 更新标签状态
            tabs.forEach(t => t.classList.remove('active'));
            this.classList.add('active');
            
            // 更新标签内容
            tabPanels.forEach(panel => panel.classList.remove('active'));
            document.getElementById(`${tabId}-panel`).classList.add('active');
        });
    });
    
    // 数据类型选择
    dataTypeRadios.forEach(radio => {
        radio.addEventListener('change', function() {
            dataType = this.value;
            
            // 显示/隐藏配置面板
            panelConfig.style.display = dataType === 'panel' ? 'block' : 'none';
            pivotConfig.style.display = dataType === 'pivot' ? 'block' : 'none';
            wideToLongConfig.style.display = dataType === 'wideToLong' ? 'block' : 'none';
            
            // 如果是面板数据，填充下拉选项
            if (dataType === 'panel' && originalData.length > 0) {
                populateColumnSelects();
            }
            
            // 如果是行转列数据，填充下拉选项
            if (dataType === 'pivot' && originalData.length > 0) {
                populateColumnSelects();
            }
            
            // 如果是宽表转长表数据，填充下拉选项
            if (dataType === 'wideToLong' && originalData.length > 0) {
                populateColumnSelects();
            }
        });
    });
    
    // 文件选择事件
    fileInput.addEventListener('change', function() {
        const file = this.files[0];
        if (file) {
            fileInfo.textContent = `已选择: ${file.name}`;
            uploadBtn.disabled = false;
        } else {
            fileInfo.textContent = '支持 .xlsx 和 .xls 格式';
            uploadBtn.disabled = true;
        }
    });
    
    // 上传按钮点击事件
    uploadBtn.addEventListener('click', function() {
        // 检查SheetJS库是否加载
        if (typeof XLSX === 'undefined') {
            showMessage('SheetJS库未加载，请刷新页面重试', 'error', 'upload-panel');
            return;
        }
        
        const file = fileInput.files[0];
        if (!file) {
            showMessage('请先选择一个Excel文件', 'error', 'upload-panel');
            return;
        }
        
        if (!file.name.match(/\.(xlsx|xls)$/)) {
            showMessage('请选择有效的Excel文件（.xlsx或.xls格式）', 'error', 'upload-panel');
            return;
        }
        
        showLoading();
        
        const reader = new FileReader();
        
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                
                // 获取第一个工作表
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // 将工作表转换为JSON
                originalData = XLSX.utils.sheet_to_json(worksheet);
                cleanedData = [...originalData];
                
                if (originalData.length === 0) {
                    hideLoading();
                    showMessage('Excel文件中没有数据', 'error', 'upload-panel');
                    return;
                }
                
                // 自动检测数据类型
                detectDataType();
                
                // 填充变量选择
                populateVariableList();
                
                // 切换到数据类型标签
                switchToTab('datatype');
                
                hideLoading();
                showMessage('Excel文件解析成功', 'success', 'upload-panel');
            } catch (error) {
                console.error('解析Excel文件时出错:', error);
                hideLoading();
                showMessage('解析Excel文件时出错，请检查文件格式', 'error', 'upload-panel');
            }
        };
        
        reader.onerror = function() {
            hideLoading();
            showMessage('读取文件时出错', 'error', 'upload-panel');
        };
        
        reader.readAsArrayBuffer(file);
    });
    
    // 自动检测数据类型
    function detectDataType() {
        if (originalData.length === 0) return;
        
        const headers = Object.keys(originalData[0]);
        let detectedType = 'crossSection';
        let timeColumns = [];
        let idColumns = [];
        
        // 检测可能的时间列
        headers.forEach(header => {
            const headerLower = header.toLowerCase();
            if (headerLower.includes('year') || headerLower.includes('date') || headerLower.includes('time') || headerLower.includes('month') || headerLower.includes('quarter')) {
                timeColumns.push(header);
            }
            if (headerLower.includes('id') || headerLower.includes('code') || headerLower.includes('name') || headerLower.includes('country') || headerLower.includes('firm') || headerLower.includes('industry') || headerLower.includes('sector') || headerLower.includes('region')) {
                idColumns.push(header);
            }
        });
        
        // 检测是否为面板数据
        if (timeColumns.length > 0 && idColumns.length > 0) {
            // 检查时间列的唯一值数量
            const timeColumn = timeColumns[0];
            const timeValues = new Set();
            originalData.forEach(row => {
                if (row[timeColumn] !== undefined && row[timeColumn] !== null && row[timeColumn] !== '') {
                    timeValues.add(row[timeColumn]);
                }
            });
            
            if (timeValues.size > 1) {
                detectedType = 'panel';
            }
        }
        
        // 检测是否为行转列数据
        if (headers.length <= 3 && originalData.length > headers.length * 2) {
            detectedType = 'pivot';
        }
        
        // 检测是否为宽表转长表数据（如年份作为列名）
        if (headers.length > 3) {
            let yearLikeColumns = 0;
            headers.forEach(header => {
                // 检查是否为年份格式（如2011, 2012等）
                const headerTrimmed = header.trim();
                if (/^\d{4}$/.test(headerTrimmed)) {
                    yearLikeColumns++;
                }
            });
            
            // 如果有3个或更多看起来像年份的列，且第一列看起来像标识列，则认为是宽表转长表数据
            if (yearLikeColumns >= 3 && idColumns.length > 0) {
                detectedType = 'wideToLong';
            }
        }
        
        // 更新检测结果
        detectionResult.innerHTML = `
            <h3>自动检测结果</h3>
            <p>检测到的数据类型: <strong>${getDataTypeLabel(detectedType)}</strong></p>
            <p>建议: 请确认数据类型是否正确，如需修改请在下方选择</p>
        `;
        
        // 选中对应的单选按钮
        document.querySelector(`input[name="dataType"][value="${detectedType}"]`).checked = true;
        dataType = detectedType;
        
        // 显示/隐藏配置面板
        panelConfig.style.display = detectedType === 'panel' ? 'block' : 'none';
        pivotConfig.style.display = detectedType === 'pivot' ? 'block' : 'none';
        wideToLongConfig.style.display = detectedType === 'wideToLong' ? 'block' : 'none';
        
        // 填充下拉选项
        if (detectedType === 'panel' || detectedType === 'pivot' || detectedType === 'wideToLong') {
            populateColumnSelects();
        }
    }
    
    // 获取数据类型标签
    function getDataTypeLabel(type) {
        switch (type) {
            case 'crossSection': return '截面数据';
            case 'panel': return '面板数据';
            case 'pivot': return '行转列数据';
            case 'wideToLong': return '宽表转长表数据';
            default: return '未知';
        }
    }
    
    // 填充列选择下拉框
    function populateColumnSelects() {
        const headers = Object.keys(originalData[0]);
        
        // 面板数据配置
        const individualColumn = document.getElementById('individualColumn');
        const timeColumn = document.getElementById('timeColumn');
        
        if (individualColumn) {
            individualColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                individualColumn.appendChild(option);
            });
        }
        
        if (timeColumn) {
            timeColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                timeColumn.appendChild(option);
            });
        }
        
        // 行转列配置
        const idColumn = document.getElementById('idColumn');
        const variableColumn = document.getElementById('variableColumn');
        const valueColumn = document.getElementById('valueColumn');
        
        if (idColumn) {
            idColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                idColumn.appendChild(option);
            });
        }
        
        if (variableColumn) {
            variableColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                variableColumn.appendChild(option);
            });
        }
        
        if (valueColumn) {
            valueColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                valueColumn.appendChild(option);
            });
        }
        
        // 宽表转长表配置
        const wideIdColumn = document.getElementById('wideIdColumn');
        const timeStartColumn = document.getElementById('timeStartColumn');
        const timeEndColumn = document.getElementById('timeEndColumn');
        
        if (wideIdColumn) {
            wideIdColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                wideIdColumn.appendChild(option);
            });
            // 默认选择第一列
            if (headers.length > 0) {
                wideIdColumn.value = headers[0];
            }
        }
        
        if (timeStartColumn) {
            timeStartColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                timeStartColumn.appendChild(option);
            });
            // 默认选择第二列
            if (headers.length > 1) {
                timeStartColumn.value = headers[1];
            }
        }
        
        if (timeEndColumn) {
            timeEndColumn.innerHTML = '';
            headers.forEach(header => {
                const option = document.createElement('option');
                option.value = header;
                option.textContent = header;
                timeEndColumn.appendChild(option);
            });
            // 默认选择最后一列
            if (headers.length > 0) {
                timeEndColumn.value = headers[headers.length - 1];
            }
        }
    }
    
    // 填充变量选择列表
    function populateVariableList() {
        if (originalData.length === 0) return;
        
        const headers = Object.keys(originalData[0]);
        variableList.innerHTML = '';
        
        headers.forEach(header => {
            const div = document.createElement('div');
            div.className = 'checkbox-option';
            div.innerHTML = `
                <input type="checkbox" value="${header}" checked>
                <span>${header}</span>
            `;
            variableList.appendChild(div);
        });
        
        // 更新选中的变量
        updateSelectedVariables();
    }
    
    // 更新选中的变量
    function updateSelectedVariables() {
        const checkboxes = variableList.querySelectorAll('input[type="checkbox"]');
        selectedVariables = [];
        
        checkboxes.forEach(checkbox => {
            if (checkbox.checked) {
                selectedVariables.push(checkbox.value);
            }
        });
    }
    
    // 全选变量
    selectAllVars.addEventListener('click', function() {
        const checkboxes = variableList.querySelectorAll('input[type="checkbox"]');
        checkboxes.forEach(checkbox => {
            checkbox.checked = true;
        });
        updateSelectedVariables();
    });
    
    // 取消全选变量
    deselectAllVars.addEventListener('click', function() {
        const checkboxes = variableList.querySelectorAll('input[type="checkbox"]');
        checkboxes.forEach(checkbox => {
            checkbox.checked = false;
        });
        updateSelectedVariables();
    });
    
    // 变量选择变化事件
    variableList.addEventListener('change', function(e) {
        if (e.target.type === 'checkbox') {
            updateSelectedVariables();
        }
    });
    
    // 执行数据清洗
    executeCleaning.addEventListener('click', function() {
        if (originalData.length === 0) {
            showMessage('请先上传Excel文件', 'error', 'cleaning-panel');
            return;
        }
        
        if (selectedVariables.length === 0) {
            showMessage('请至少选择一个变量', 'error', 'cleaning-panel');
            return;
        }
        
        showLoading();
        
        // 复制原始数据
        cleanedData = JSON.parse(JSON.stringify(originalData));
        
        // 应用变量选择
        cleanedData = cleanedData.map(row => {
            const newRow = {};
            selectedVariables.forEach(varName => {
                newRow[varName] = row[varName];
            });
            return newRow;
        });
        
        // 执行清洗操作
        try {
            // 1. 删除重复项
            if (removeDuplicates.checked) {
                cleanedData = removeDuplicateRows(cleanedData);
            }
            
            // 2. 处理缺失值
            if (removeMissing.checked) {
                cleanedData = removeRowsWithMissingValues(cleanedData);
            } else if (fillMissing.checked) {
                cleanedData = fillMissingValues(cleanedData, fillMethod.value);
            }
            
            // 3. 文本清洗
            if (trimSpaces.checked) {
                cleanedData = trimSpacesInData(cleanedData);
            }
            
            if (cleanText.checked) {
                cleanedData = cleanTextInData(cleanedData);
            }
            
            // 4. 日期格式统一
            if (normalizeDates.checked) {
                cleanedData = normalizeDateFormats(cleanedData, dateFormat.value);
            }
            
            // 5. 数据缩尾
            if (winsorize.checked) {
                cleanedData = winsorizeData(cleanedData, parseFloat(lowerBound.value), parseFloat(upperBound.value));
            }
            
            // 6. 异常值处理
            if (removeOutliers.checked) {
                cleanedData = removeOutliersFromData(cleanedData, outlierMethod.value);
            }
            
            // 7. 数值转换
            if (normalizeValues.checked) {
                cleanedData = normalizeNumericData(cleanedData);
            }
            
            if (standardizeValues.checked) {
                cleanedData = standardizeNumericData(cleanedData);
            }
            
            // 8. 文本转换
            if (lowercase.checked) {
                cleanedData = convertTextCase(cleanedData, 'lower');
            } else if (uppercase.checked) {
                cleanedData = convertTextCase(cleanedData, 'upper');
            } else if (titlecase.checked) {
                cleanedData = convertTextCase(cleanedData, 'title');
            }
            
            // 9. 行转列处理
            if (dataType === 'pivot') {
                cleanedData = pivotData(cleanedData);
            }
            
            // 10. 宽表转长表处理
            if (dataType === 'wideToLong') {
                cleanedData = wideToLongData(cleanedData);
            }
            
            hideLoading();
            
            // 更新结果统计
            updateResultStats();
            
            // 显示结果预览
            showResultPreview();
            
            // 切换到导出标签
            switchToTab('export');
            
            showMessage('数据清洗完成', 'success', 'cleaning-panel');
        } catch (error) {
            console.error('数据清洗时出错:', error);
            hideLoading();
            showMessage('数据清洗时出错，请检查数据格式', 'error', 'cleaning-panel');
        }
    });
    
    // 删除重复行
    function removeDuplicateRows(data) {
        const seen = new Set();
        return data.filter(row => {
            const str = JSON.stringify(row);
            if (seen.has(str)) {
                return false;
            }
            seen.add(str);
            return true;
        });
    }
    
    // 删除含有缺失值的行
    function removeRowsWithMissingValues(data) {
        return data.filter(row => {
            return Object.values(row).every(value => {
                return value !== undefined && value !== null && value !== '';
            });
        });
    }
    
    // 填充缺失值
    function fillMissingValues(data, method) {
        return data.map(row => {
            const newRow = { ...row };
            
            Object.keys(newRow).forEach(key => {
                if (newRow[key] === undefined || newRow[key] === null || newRow[key] === '') {
                    switch (method) {
                        case 'mean':
                            const mean = calculateMean(data, key);
                            newRow[key] = mean;
                            break;
                        case 'median':
                            const median = calculateMedian(data, key);
                            newRow[key] = median;
                            break;
                        case 'mode':
                            const mode = calculateMode(data, key);
                            newRow[key] = mode;
                            break;
                        case 'zero':
                            newRow[key] = 0;
                            break;
                        case 'empty':
                            newRow[key] = '';
                            break;
                    }
                }
            });
            
            return newRow;
        });
    }
    
    // 计算均值
    function calculateMean(data, key) {
        const values = data.map(row => row[key]).filter(val => !isNaN(val) && val !== undefined && val !== null && val !== '');
        if (values.length === 0) return 0;
        const sum = values.reduce((acc, val) => acc + parseFloat(val), 0);
        return sum / values.length;
    }
    
    // 计算中位数
    function calculateMedian(data, key) {
        const values = data.map(row => row[key]).filter(val => !isNaN(val) && val !== undefined && val !== null && val !== '').map(val => parseFloat(val)).sort((a, b) => a - b);
        if (values.length === 0) return 0;
        const mid = Math.floor(values.length / 2);
        return values.length % 2 !== 0 ? values[mid] : (values[mid - 1] + values[mid]) / 2;
    }
    
    // 计算众数
    function calculateMode(data, key) {
        const counts = {};
        data.forEach(row => {
            const val = row[key];
            if (val !== undefined && val !== null && val !== '') {
                counts[val] = (counts[val] || 0) + 1;
            }
        });
        
        let maxCount = 0;
        let mode = null;
        
        Object.entries(counts).forEach(([val, count]) => {
            if (count > maxCount) {
                maxCount = count;
                mode = val;
            }
        });
        
        return mode;
    }
    
    // 去除空格
    function trimSpacesInData(data) {
        return data.map(row => {
            const newRow = { ...row };
            Object.keys(newRow).forEach(key => {
                if (typeof newRow[key] === 'string') {
                    newRow[key] = newRow[key].trim();
                }
            });
            return newRow;
        });
    }
    
    // 清理文本
    function cleanTextInData(data) {
        return data.map(row => {
            const newRow = { ...row };
            Object.keys(newRow).forEach(key => {
                if (typeof newRow[key] === 'string') {
                    // 移除控制字符
                    newRow[key] = newRow[key].replace(/[\x00-\x1F\x7F]/g, '');
                    // 移除多余的空格
                    newRow[key] = newRow[key].replace(/\s+/g, ' ').trim();
                }
            });
            return newRow;
        });
    }
    
    // 统一日期格式
    function normalizeDateFormats(data, format) {
        return data.map(row => {
            const newRow = { ...row };
            Object.keys(newRow).forEach(key => {
                const val = newRow[key];
                if (val && typeof val === 'string') {
                    // 尝试解析日期
                    const date = new Date(val);
                    if (!isNaN(date.getTime())) {
                        switch (format) {
                            case 'YYYY-MM-DD':
                                newRow[key] = date.toISOString().split('T')[0];
                                break;
                            case 'YYYY/MM/DD':
                                newRow[key] = `${date.getFullYear()}/${String(date.getMonth() + 1).padStart(2, '0')}/${String(date.getDate()).padStart(2, '0')}`;
                                break;
                            case 'DD/MM/YYYY':
                                newRow[key] = `${String(date.getDate()).padStart(2, '0')}/${String(date.getMonth() + 1).padStart(2, '0')}/${date.getFullYear()}`;
                                break;
                            case 'MM/DD/YYYY':
                                newRow[key] = `${String(date.getMonth() + 1).padStart(2, '0')}/${String(date.getDate()).padStart(2, '0')}/${date.getFullYear()}`;
                                break;
                        }
                    }
                }
            });
            return newRow;
        });
    }
    
    // 数据缩尾
    function winsorizeData(data, lowerPct, upperPct) {
        const result = JSON.parse(JSON.stringify(data));
        
        Object.keys(result[0]).forEach(key => {
            // 收集数值
            const values = result.map(row => row[key]).filter(val => !isNaN(val) && val !== undefined && val !== null && val !== '').map(val => parseFloat(val));
            
            if (values.length > 0) {
                // 计算分位数
                values.sort((a, b) => a - b);
                const lowerIndex = Math.floor(values.length * (lowerPct / 100));
                const upperIndex = Math.floor(values.length * (upperPct / 100));
                const lowerBound = values[lowerIndex];
                const upperBound = values[upperIndex];
                
                // 应用缩尾
                result.forEach(row => {
                    const val = parseFloat(row[key]);
                    if (!isNaN(val)) {
                        if (val < lowerBound) row[key] = lowerBound;
                        if (val > upperBound) row[key] = upperBound;
                    }
                });
            }
        });
        
        return result;
    }
    
    // 删除异常值
    function removeOutliersFromData(data, method) {
        if (method === 'iqr') {
            return removeOutliersByIQR(data);
        } else if (method === 'zscore') {
            return removeOutliersByZScore(data);
        }
        return data;
    }
    
    // 使用IQR方法删除异常值
    function removeOutliersByIQR(data) {
        const result = [];
        
        data.forEach(row => {
            let isOutlier = false;
            
            Object.keys(row).forEach(key => {
                const val = parseFloat(row[key]);
                if (!isNaN(val)) {
                    // 计算该列的IQR
                    const values = data.map(r => parseFloat(r[key])).filter(v => !isNaN(v));
                    if (values.length > 0) {
                        values.sort((a, b) => a - b);
                        const q1 = values[Math.floor(values.length * 0.25)];
                        const q3 = values[Math.floor(values.length * 0.75)];
                        const iqr = q3 - q1;
                        const lowerBound = q1 - 1.5 * iqr;
                        const upperBound = q3 + 1.5 * iqr;
                        
                        if (val < lowerBound || val > upperBound) {
                            isOutlier = true;
                        }
                    }
                }
            });
            
            if (!isOutlier) {
                result.push(row);
            }
        });
        
        return result;
    }
    
    // 使用Z-score方法删除异常值
    function removeOutliersByZScore(data) {
        const result = [];
        
        data.forEach(row => {
            let isOutlier = false;
            
            Object.keys(row).forEach(key => {
                const val = parseFloat(row[key]);
                if (!isNaN(val)) {
                    // 计算该列的均值和标准差
                    const values = data.map(r => parseFloat(r[key])).filter(v => !isNaN(v));
                    if (values.length > 0) {
                        const mean = values.reduce((sum, v) => sum + v, 0) / values.length;
                        const stdDev = Math.sqrt(values.reduce((sum, v) => sum + Math.pow(v - mean, 2), 0) / values.length);
                        const zScore = Math.abs((val - mean) / stdDev);
                        
                        if (zScore > 3) {
                            isOutlier = true;
                        }
                    }
                }
            });
            
            if (!isOutlier) {
                result.push(row);
            }
        });
        
        return result;
    }
    
    // 数据范围标准化
    function normalizeNumericData(data) {
        const result = JSON.parse(JSON.stringify(data));
        
        Object.keys(result[0]).forEach(key => {
            // 收集数值
            const values = result.map(row => row[key]).filter(val => !isNaN(val) && val !== undefined && val !== null && val !== '').map(val => parseFloat(val));
            
            if (values.length > 0) {
                const min = Math.min(...values);
                const max = Math.max(...values);
                const range = max - min;
                
                if (range > 0) {
                    // 应用标准化
                    result.forEach(row => {
                        const val = parseFloat(row[key]);
                        if (!isNaN(val)) {
                            row[key] = (val - min) / range;
                        }
                    });
                }
            }
        });
        
        return result;
    }
    
    // 数据标准化（均值为0，标准差为1）
    function standardizeNumericData(data) {
        const result = JSON.parse(JSON.stringify(data));
        
        Object.keys(result[0]).forEach(key => {
            // 收集数值
            const values = result.map(row => row[key]).filter(val => !isNaN(val) && val !== undefined && val !== null && val !== '').map(val => parseFloat(val));
            
            if (values.length > 0) {
                const mean = values.reduce((sum, val) => sum + val, 0) / values.length;
                const stdDev = Math.sqrt(values.reduce((sum, val) => sum + Math.pow(val - mean, 2), 0) / values.length);
                
                if (stdDev > 0) {
                    // 应用标准化
                    result.forEach(row => {
                        const val = parseFloat(row[key]);
                        if (!isNaN(val)) {
                            row[key] = (val - mean) / stdDev;
                        }
                    });
                }
            }
        });
        
        return result;
    }
    
    // 文本大小写转换
    function convertTextCase(data, caseType) {
        return data.map(row => {
            const newRow = { ...row };
            Object.keys(newRow).forEach(key => {
                if (typeof newRow[key] === 'string') {
                    switch (caseType) {
                        case 'lower':
                            newRow[key] = newRow[key].toLowerCase();
                            break;
                        case 'upper':
                            newRow[key] = newRow[key].toUpperCase();
                            break;
                        case 'title':
                            newRow[key] = newRow[key].replace(/\b\w+/g, word => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase());
                            break;
                    }
                }
            });
            return newRow;
        });
    }
    
    // 行转列
    function pivotData(data) {
        const idColumn = document.getElementById('idColumn').value;
        const variableColumn = document.getElementById('variableColumn').value;
        const valueColumn = document.getElementById('valueColumn').value;
        
        if (!idColumn || !variableColumn || !valueColumn) {
            return data;
        }
        
        const pivoted = {};
        
        data.forEach(row => {
            const id = row[idColumn];
            const variable = row[variableColumn];
            const value = row[valueColumn];
            
            if (!pivoted[id]) {
                pivoted[id] = { [idColumn]: id };
            }
            
            pivoted[id][variable] = value;
        });
        
        return Object.values(pivoted);
    }
    
    // 宽表转长表
    function wideToLongData(data) {
        const wideIdColumn = document.getElementById('wideIdColumn').value;
        const timeStartColumn = document.getElementById('timeStartColumn').value;
        const timeEndColumn = document.getElementById('timeEndColumn').value;
        const newTimeColumnName = document.getElementById('newTimeColumnName').value || 'year';
        const newValueColumnName = document.getElementById('newValueColumnName').value || 'value';
        
        if (!wideIdColumn || !timeStartColumn || !timeEndColumn) {
            return data;
        }
        
        const result = [];
        const headers = Object.keys(data[0]);
        
        // 找到时间列的范围
        const startIndex = headers.indexOf(timeStartColumn);
        const endIndex = headers.indexOf(timeEndColumn);
        
        if (startIndex === -1 || endIndex === -1 || startIndex > endIndex) {
            return data;
        }
        
        data.forEach(row => {
            const idValue = row[wideIdColumn];
            
            // 遍历时间列范围
            for (let i = startIndex; i <= endIndex; i++) {
                const timeColumn = headers[i];
                const value = row[timeColumn];
                
                if (value !== undefined && value !== null && value !== '') {
                    result.push({
                        [wideIdColumn]: idValue,
                        [newTimeColumnName]: timeColumn,
                        [newValueColumnName]: value
                    });
                }
            }
        });
        
        return result;
    }
    
    // 切换到指定标签
    function switchToTab(tabId) {
        tabs.forEach(tab => {
            if (tab.dataset.tab === tabId) {
                tab.click();
            }
        });
    }
    
    // 更新结果统计
    function updateResultStats() {
        if (cleanedData.length === 0) return;
        
        const originalCount = originalData.length;
        const cleanedCount = cleanedData.length;
        const variableCount = Object.keys(cleanedData[0]).length;
        const removedCount = originalCount - cleanedCount;
        
        resultStats.innerHTML = `
            <div class="result-stat-card">
                <h4>原始数据行数</h4>
                <div class="value">${originalCount}</div>
            </div>
            <div class="result-stat-card">
                <h4>清洗后数据行数</h4>
                <div class="value">${cleanedCount}</div>
            </div>
            <div class="result-stat-card">
                <h4>删除的行数</h4>
                <div class="value">${removedCount}</div>
            </div>
            <div class="result-stat-card">
                <h4>变量数量</h4>
                <div class="value">${variableCount}</div>
            </div>
        `;
    }
    
    // 显示结果预览
    function showResultPreview() {
        if (cleanedData.length === 0) {
            resultPreview.innerHTML = '<p>清洗后的数据为空</p>';
            return;
        }
        
        // 只显示前20行
        const previewData = cleanedData.slice(0, 20);
        const headers = Object.keys(previewData[0]);
        
        let tableHTML = '<table>';
        
        // 添加表头
        tableHTML += '<thead><tr>';
        headers.forEach(header => {
            tableHTML += `<th>${header}</th>`;
        });
        tableHTML += '</tr></thead>';
        
        // 添加数据行
        tableHTML += '<tbody>';
        previewData.forEach(row => {
            tableHTML += '<tr>';
            headers.forEach(header => {
                const value = row[header] !== undefined ? row[header] : '';
                tableHTML += `<td>${value}</td>`;
            });
            tableHTML += '</tr>';
        });
        tableHTML += '</tbody>';
        
        tableHTML += '</table>';
        
        if (cleanedData.length > 20) {
            tableHTML += `<p style="margin-top: 10px; color: #718096; font-size: 14px;">只显示前20行，共 ${cleanedData.length} 行数据</p>`;
        }
        
        resultPreview.innerHTML = tableHTML;
    }
    
    // 导出为Excel
    exportExcel.addEventListener('click', function() {
        if (cleanedData.length === 0) {
            showMessage('没有可导出的数据', 'error', 'export-panel');
            return;
        }
        
        // 创建工作簿
        const workbook = XLSX.utils.book_new();
        const worksheet = XLSX.utils.json_to_sheet(cleanedData);
        
        // 添加工作表
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Cleaned Data');
        
        // 导出文件
        XLSX.writeFile(workbook, 'cleaned_data.xlsx');
        
        showMessage('数据已成功导出为Excel文件', 'success', 'export-panel');
    });
    
    // 导出为CSV
    exportCSV.addEventListener('click', function() {
        if (cleanedData.length === 0) {
            showMessage('没有可导出的数据', 'error', 'export-panel');
            return;
        }
        
        // 创建CSV内容
        const csvContent = convertToCSV(cleanedData);
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.setAttribute('href', url);
        link.setAttribute('download', 'cleaned_data.csv');
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        
        showMessage('数据已成功导出为CSV文件', 'success', 'export-panel');
    });
    
    // 全局导出Excel
    globalExportExcel.addEventListener('click', function() {
        if (cleanedData.length === 0) {
            showMessage('没有可导出的数据', 'error', 'upload-panel');
            return;
        }
        
        // 创建工作簿
        const workbook = XLSX.utils.book_new();
        const worksheet = XLSX.utils.json_to_sheet(cleanedData);
        
        // 添加工作表
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Cleaned Data');
        
        // 导出文件
        XLSX.writeFile(workbook, 'cleaned_data.xlsx');
        
        showMessage('数据已成功导出为Excel文件', 'success', 'upload-panel');
    });
    
    // 全局导出CSV
    globalExportCSV.addEventListener('click', function() {
        if (cleanedData.length === 0) {
            showMessage('没有可导出的数据', 'error', 'upload-panel');
            return;
        }
        
        // 创建CSV内容
        const csvContent = convertToCSV(cleanedData);
        const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.setAttribute('href', url);
        link.setAttribute('download', 'cleaned_data.csv');
        link.style.visibility = 'hidden';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        
        showMessage('数据已成功导出为CSV文件', 'success', 'upload-panel');
    });
    
    // 转换为CSV
    function convertToCSV(data) {
        if (data.length === 0) return '';
        
        const headers = Object.keys(data[0]);
        const csvHeaders = headers.join(',');
        
        const csvRows = data.map(row => {
            return headers.map(header => {
                const value = row[header];
                if (typeof value === 'string' && (value.includes(',') || value.includes('"') || value.includes('\n'))) {
                    return '"' + value.replace(/"/g, '""') + '"';
                }
                return value;
            }).join(',');
        });
        
        return [csvHeaders, ...csvRows].join('\n');
    }
    
    // 显示加载动画
    function showLoading() {
        loadingOverlay.style.display = 'flex';
    }
    
    // 隐藏加载动画
    function hideLoading() {
        loadingOverlay.style.display = 'none';
    }
    
    // 显示消息
    function showMessage(text, type, panelId) {
        const panel = document.getElementById(panelId);
        if (!panel) return;
        
        // 清除之前的消息
        const existingMessage = panel.querySelector('.error-message, .success-message');
        if (existingMessage) {
            existingMessage.remove();
        }
        
        // 创建新消息
        const messageElement = document.createElement('div');
        messageElement.className = type === 'error' ? 'error-message' : 'success-message';
        messageElement.textContent = text;
        
        // 插入到面板顶部
        panel.insertBefore(messageElement, panel.firstChild);
        
        // 3秒后自动清除消息
        setTimeout(() => {
            if (messageElement.parentNode) {
                messageElement.remove();
            }
        }, 3000);
    }
    
    // 初始化
    function init() {
        // 设置初始状态
        uploadBtn.disabled = true;
        
        // 隐藏配置面板
        panelConfig.style.display = 'none';
        pivotConfig.style.display = 'none';
        wideToLongConfig.style.display = 'none';
        
        // 隐藏选项
        document.querySelector('.fill-options').style.display = 'none';
        document.querySelector('.date-options').style.display = 'none';
        document.querySelector('.winsorize-options').style.display = 'none';
        document.querySelector('.outlier-options').style.display = 'none';
    }
    
    // 初始化应用
    init();
});