document.addEventListener('DOMContentLoaded', function() {
    const fileInput = document.getElementById('fileInput');
    const uploadBtn = document.getElementById('uploadBtn');
    const dataTableContainer = document.getElementById('dataTableContainer');
    
    uploadBtn.addEventListener('click', function() {
        const file = fileInput.files[0];
        if (!file) {
            showMessage('请先选择一个Excel文件', 'error');
            return;
        }
        
        if (!file.name.match(/\.(xlsx|xls)$/)) {
            showMessage('请选择有效的Excel文件（.xlsx或.xls格式）', 'error');
            return;
        }
        
        const reader = new FileReader();
        
        reader.onload = function(e) {
            try {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                
                // 获取第一个工作表
                const firstSheetName = workbook.SheetNames[0];
                const worksheet = workbook.Sheets[firstSheetName];
                
                // 将工作表转换为JSON
                const jsonData = XLSX.utils.sheet_to_json(worksheet);
                
                if (jsonData.length === 0) {
                    showMessage('Excel文件中没有数据', 'error');
                    return;
                }
                
                // 生成表格并显示数据
                generateTable(jsonData);
                showMessage('Excel文件解析成功', 'success');
            } catch (error) {
                console.error('解析Excel文件时出错:', error);
                showMessage('解析Excel文件时出错，请检查文件格式', 'error');
            }
        };
        
        reader.onerror = function() {
            showMessage('读取文件时出错', 'error');
        };
        
        reader.readAsArrayBuffer(file);
    });
    
    function generateTable(data) {
        if (data.length === 0) {
            dataTableContainer.innerHTML = '<p>没有数据可显示</p>';
            return;
        }
        
        // 获取表头
        const headers = Object.keys(data[0]);
        
        // 创建表格
        let tableHTML = '<table>';
        
        // 添加表头
        tableHTML += '<thead><tr>';
        headers.forEach(header => {
            tableHTML += `<th>${header}</th>`;
        });
        tableHTML += '</tr></thead>';
        
        // 添加数据行
        tableHTML += '<tbody>';
        data.forEach(row => {
            tableHTML += '<tr>';
            headers.forEach(header => {
                const value = row[header] !== undefined ? row[header] : '';
                tableHTML += `<td>${value}</td>`;
            });
            tableHTML += '</tr>';
        });
        tableHTML += '</tbody>';
        
        tableHTML += '</table>';
        
        dataTableContainer.innerHTML = tableHTML;
    }
    
    function showMessage(text, type) {
        // 清除之前的消息
        const existingMessage = dataTableContainer.querySelector('.error-message, .success-message');
        if (existingMessage) {
            existingMessage.remove();
        }
        
        // 创建新消息
        const messageElement = document.createElement('div');
        messageElement.className = type === 'error' ? 'error-message' : 'success-message';
        messageElement.textContent = text;
        
        dataTableContainer.insertBefore(messageElement, dataTableContainer.firstChild);
        
        // 3秒后自动清除消息
        setTimeout(() => {
            if (messageElement.parentNode) {
                messageElement.remove();
            }
        }, 3000);
    }
});