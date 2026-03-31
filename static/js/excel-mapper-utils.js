/**
 * Excel Mapper AI - 工具函数库 (Vue2 版本)
 */

// Element.closest() polyfill for IE
if (!Element.prototype.closest) {
    Element.prototype.closest = function(selector) {
        var element = this;
        while (element && element !== document) {
            if (element.matches && element.matches(selector)) {
                return element;
            }
            element = element.parentElement;
        }
        return null;
    };
}

// Element.matches() polyfill for IE
if (!Element.prototype.matches) {
    Element.prototype.matches = 
        Element.prototype.matchesSelector || 
        Element.prototype.mozMatchesSelector ||
        Element.prototype.msMatchesSelector || 
        Element.prototype.oMatchesSelector || 
        Element.prototype.webkitMatchesSelector ||
        function(s) {
            var matches = (this.document || this.ownerDocument).querySelectorAll(s);
            var i = matches.length;
            while (--i >= 0 && matches.item(i) !== this) {}
            return i > -1;
        };
}

const ExcelMapperUtils = {
    /**
     * 将列索引转换为Excel列名 (0 -> A, 1 -> B, 26 -> AA)
     * @param {number} index - 列索引
     * @returns {string} Excel列名
     */
    indexToColumnLetter(index) {
        let letter = '';
        while (index >= 0) {
            letter = String.fromCharCode((index % 26) + 65) + letter;
            index = Math.floor(index / 26) - 1;
        }
        return letter;
    },

    /**
     * 提取柜信息行中的所有字段
     * @param {Array} rowData - 行数据数组
     * @returns {Array<string>} 字段数组
     */
    extractAllCabinetFields(rowData) {
        const fields = [];
        const fieldKeywords = [
            '柜号', '箱柜柜号', '设备编号', '编号', '型号', '箱柜型号', 
            '名称', '箱柜名称', '柜名', '尺寸', '数量', '备注'
        ];
        
        for (let i = 0; i < rowData.length; i++) {
            const cell = rowData[i];
            if (!cell) continue;
            
            const cellStr = String(cell).trim();
            const matchedKeyword = fieldKeywords.find(kw => cellStr.includes(kw));
            
            if (matchedKeyword) {
                if (cellStr.includes('：') || cellStr.includes(':')) {
                    const parts = cellStr.split(/[：:]/);
                    if (parts.length >= 2) {
                        const fieldName = parts[0].trim();
                        const fieldValue = parts[1].trim();
                        if (fieldValue) {
                            fields.push(`${fieldName}:${fieldValue}`);
                        } else if (i + 1 < rowData.length && rowData[i + 1]) {
                            const nextValue = String(rowData[i + 1]).trim();
                            if (nextValue && !fieldKeywords.some(kw => nextValue.includes(kw))) {
                                fields.push(`${fieldName}:${nextValue}`);
                            }
                        }
                    }
                } else if (i + 1 < rowData.length && rowData[i + 1]) {
                    const nextValue = String(rowData[i + 1]).trim();
                    if (nextValue && !fieldKeywords.some(kw => nextValue.includes(kw))) {
                        fields.push(`${matchedKeyword}:${nextValue}`);
                    }
                }
            }
        }
        return fields;
    },

    /**
     * 从行数据中提取值
     * @param {Array} rowData - 行数据
     * @param {number} valueCol - 值所在列
     * @param {Array<string>} keywords - 关键词列表
     * @returns {string} 提取的值
     */
    extractValueFromRow(rowData, valueCol, keywords) {
        if (valueCol < rowData.length && rowData[valueCol]) {
            const val = rowData[valueCol];
            if (val.includes('：') || val.includes(':')) {
                const parts = val.split(/[：:]/);
                if (parts.length > 1 && parts[1].trim()) return parts[1].trim();
            }
            if (!keywords.some(kw => val.includes(kw))) return val;
        }
        
        for (let i = 0; i < rowData.length; i++) {
            const cell = rowData[i] || '';
            if (keywords.some(kw => cell.includes(kw))) {
                if (cell.includes('：') || cell.includes(':')) {
                    const parts = cell.split(/[：:]/);
                    if (parts.length > 1 && parts[1].trim()) return parts[1].trim();
                }
                if (i + 1 < rowData.length && rowData[i + 1]) return rowData[i + 1];
            }
        }
        return '';
    },

    /**
     * 在行中查找关键词
     * @param {Array} rowData - 行数据
     * @param {Array<string>} keywords - 关键词列表
     * @returns {string|null} 找到的关键词
     */
    findKeywordInRow(rowData, keywords) {
        for (const cell of rowData) {
            if (cell) {
                for (const kw of keywords) {
                    if (cell.includes(kw)) return kw;
                }
            }
        }
        return null;
    },

    /**
     * 查找值所在的列
     * @param {Array} rowData - 行数据
     * @param {number} clickedCol - 点击的列
     * @param {Array<string>} keywords - 关键词
     * @returns {number} 列索引
     */
    findValueColumn(rowData, clickedCol, keywords) {
        const targetKeywords = keywords || ['分类名称', '分类', '柜号', '柜名'];
        
        for (let c = 0; c < rowData.length; c++) {
            const cell = rowData[c] || '';
            for (const kw of targetKeywords) {
                if (cell.includes(kw)) {
                    if (cell.includes('：') || cell.includes(':')) {
                        const parts = cell.split(/[：:]/);
                        if (parts.length > 1 && parts[1].trim()) return c;
                    }
                    for (let nc = c + 1; nc < rowData.length; nc++) {
                        const nextCell = rowData[nc] || '';
                        if (nextCell && !nextCell.includes('：') && !nextCell.includes(':')) return nc;
                    }
                    break;
                }
            }
        }
        
        const cell = rowData[clickedCol] || '';
        if (cell.includes('：') || cell.includes(':')) {
            const parts = cell.split(/[：:]/);
            if (parts.length > 1 && parts[1].trim()) return clickedCol;
            return clickedCol + 1;
        }
        return clickedCol;
    },

    /**
     * 列映射的同义词配置
     */
    columnSynonyms: {
        '型号规格': ['型号规格', '规格型号', '型号', '规格'],
        '元件名称': ['元件名称', '物料名称', '产品名称', '名称', '物品名称'],
        '生产厂家': ['生产厂家', '厂商', '厂家', '品牌', '供应商'],
        '单价': ['单价', '单 价', '成本单价'],
        '总价': ['总价', '总 价', '金额', '合价'],
        '单位': ['单位', '单 位', '计量单位'],
        '数量': ['数量', '数 量', '用量'],
        '备注': ['备注', '备 注', '说明'],
        '物料编码': ['物料编码', '物料代码', '编码', '料号'],
        '产地': ['产地', '原产地', '生产地']
    },

    /**
     * 标准模板列
     */
    standardColumns: [
        '元件名称', '型号规格', '单位', '数量', 
        '单价', '总价', '生产厂家', '备注', '物料编码', '产地'
    ],

    /**
     * 显示错误消息
     * @param {string} message - 错误信息
     */
    showError(message) {
        if (window.Message) {
            window.Message.error(message);
        } else {
            alert('错误: ' + message);
        }
    },

    /**
     * 显示成功消息
     * @param {string} message - 成功信息
     */
    showSuccess(message) {
        if (window.Message) {
            window.Message.success(message);
        } else {
            alert('成功: ' + message);
        }
    },

    /**
     * 显示警告消息
     * @param {string} message - 警告信息
     */
    showWarning(message) {
        if (window.Message) {
            window.Message.warning(message);
        } else {
            alert('警告: ' + message);
        }
    },

    /**
     * 显示信息消息
     * @param {string} message - 信息
     */
    showInfo(message) {
        if (window.Message) {
            window.Message.info(message);
        } else {
            alert('提示: ' + message);
        }
    },

    /**
     * 确认对话框
     * @param {string} message - 提示信息
     * @returns {Promise<boolean>}
     */
    confirm(message) {
        if (window.MessageBox) {
            return window.MessageBox.confirm(message);
        } else {
            // 降级到原生confirm
            return Promise.resolve(confirm(message));
        }
    }
};

// 导出到全局
window.ExcelMapperUtils = ExcelMapperUtils;
