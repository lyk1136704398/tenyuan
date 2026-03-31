/**
 * Excel Mapper AI - Vue2 主应用入口
 * 简化版实现，包含核心功能
 */

new Vue({
    el: '#app',
    data: {
        // 文件相关
        currentFile: null,
        isDragover: false,
 
        // 预览数据
        previewData: null,
        sheetList: [],
        selectedSheet: '',

        // 界面状态
        showWizard: false,
        showConfigSelect: false,
        showSaveModal: false,
        showConfigManager: false,
        showConfigPreview: false,

        // 选择状态
        selectedConfig: '',
        currentStep: 1,
        selectedRow: null,
        selectedCell: null,
        sheetWizardStates: {},
        baselineSheetName: '',

        // 配置数据
        config: {
            category: null,
            cabinet: null,
            bom_header: null,
            column_mapping: {},
            skip_row_keywords: [],
            cabinet_start_keywords: [],
            sheet_name: null,
            baseline_sheet_name: null,
            apply_all_sheets: true
        },

        // 步骤配置
        steps: [
            { title: '分类行', optional: true, value: null, skipped: false, displayValue: '点击包含"分类名称"的行', matchedValue: '' },
            { title: '柜信息行', optional: false, value: null, skipped: false, displayValue: '点击表格选择柜信息行', matchedValue: '' },
            { title: '元件标题行', optional: false, value: null, skipped: false, displayValue: '点击BOM表头所在的行', matchedValue: '' },
            { title: '不导入行', optional: false, value: null, skipped: false, displayValue: '配置过滤关键词', matchedValue: '' }
        ],

        // 配置列表
        configs: [],
        configLoading: true,
        previewConfig: null,

        // 默认配置
        defaultSkipKeywords: [],

        // 输入框
        skipKeywordInput: '',
        cabinetStartKeywordInput: '',
        step4ClickTarget: 'skip',

        // 柜信息字段
        cabinetFields: ['柜号', '型号', '名称', '备注', '尺寸', '数量', '单位', '图号'],
        cabinetFieldMapping: {},
        activeCabinetField: null,

        // 列映射
        columnMapping: {},

        // 标准列（从工具类引用）
        standardColumns: ExcelMapperUtils.standardColumns,

        // 保存表单
        saveForm: {
            name: '',
            description: ''
        },

        // 结果
        result: null,

        // AI自动识别状态
        aiAnalyzing: false
    },

    computed: {
        bomColumns() {
            return this.config.bom_header && this.config.bom_header.columns ? this.config.bom_header.columns : [];
        },

        canGoNext() {
            if (this.currentStep >= 4) return false;
            switch (this.currentStep) {
                case 1:
                    return this.steps[0].value || this.steps[0].skipped;
                case 2:
                    return this.cabinetFieldMapping['柜号'] && this.cabinetFieldMapping['柜号'].value ? true : false;
                case 3:
                    return !!this.config.bom_header;
                default:
                    return false;
            }
        },
        bodyMouseMove() {
            if (typeof frmMyTemplateNewSenior == "undefined") {
                return
            }
            frmImportAICabinetBom.Body_MouseDown();
        },
        bomColumnsWithIndex() {
            if (!(this.config.bom_header && this.config.bom_header.columns)) return [];
            return this._buildBomColumnsWithIndex(
                this.config.bom_header.columns,
                this.config.bom_header.originalRow || []
            );
        }
    },

    created() {
        // 初始化柜信息字段映射
        this.cabinetFields.forEach(f => {
            this.$set(this.cabinetFieldMapping, f, { value: '', row: null, col: null });
        });
    },

    mounted() {
        this.loadConfigs();
        this.loadDefaults();
        this.loadPreferences();
    },

    watch: {
        'config.apply_all_sheets': function(newVal) {
            this._savePreferencesDebounced({ apply_all_sheets: newVal });
        }
    },

    methods: {
        // ==================== 文件处理 ====================
        handleFileSelect(event) {
            var file = event.target.files[0];
            if (file) {
                if (!this.isValidExcelFile(file)) {
                    ExcelMapperUtils.showWarning('不支持的文件格式: ' + file.name + '，仅支持 .xlsx 或 .xls 文件');
                    if (this.$refs.fileInput) this.$refs.fileInput.value = '';
                    return;
                }
                this.currentFile = file;
                this.showConfigSelect = false;
                this.result = null;
            }
        },

        removeFile() {
            this.currentFile = null;
            this.showConfigSelect = false;
            this.result = null;
            this.sheetWizardStates = {};
            this.baselineSheetName = '';
            // 清空file input的value，允许重新上传相同文件
            if (this.$refs.fileInput) {
                this.$refs.fileInput.value = '';
            }
        },

        handleDrop(event) {
            this.isDragover = false;
            var files = event.dataTransfer.files;
            if (files.length > 0) {
                var file = files[0];
                if (!this.isValidExcelFile(file)) {
                    ExcelMapperUtils.showWarning('不支持的文件格式: ' + file.name + '，仅支持 .xlsx 或 .xls 文件');
                    return;
                }
                this.currentFile = file;
                this.showConfigSelect = false;
                this.result = null;
                // 清空file input，允许后续重新上传
                if (this.$refs.fileInput) {
                    this.$refs.fileInput.value = '';
                }
            }
        },

        isValidExcelFile(file) {
            if (!file || !file.name) return false;
            var name = file.name.toLowerCase();
            return name.endsWith('.xlsx') || name.endsWith('.xls');
        },

        /**
         * 尝试读取文件头几个字节，判断 File 对象是否仍可读
         */
        _isFileReadable(file) {
            return new Promise(function(resolve) {
                if (!file) { resolve(false); return; }
                var reader = new FileReader();
                reader.onload = function() { resolve(true); };
                reader.onerror = function() { resolve(false); };
                reader.readAsArrayBuffer(file.slice(0, 8));
            });
        },

        /**
         * 守卫：文件不可读时提示用户重新上传，返回 false 阻止继续操作
         */
        async _guardFileReadable() {
            if (!this.currentFile) return false;
            var readable = await this._isFileReadable(this.currentFile);
            if (!readable) {
                this.showWizard = false;
                this.resetWizard();
                ExcelMapperUtils.showWarning('源文件已变化或被占用，请重新上传文件后再操作。');
                this.removeFile();
                return false;
            }
            return true;
        },

        /**
         * 判断一个 catch 错误是否因文件不可读（而非真正的网络问题）
         */
        async _isFileCauseError(err) {
            if (!err || !err.message) return false;
            var msg = err.message;
            if (msg.indexOf('网络连接失败') < 0 && msg.indexOf('Failed to fetch') < 0 && msg.indexOf('NetworkError') < 0) {
                return false;
            }
            return !(await this._isFileReadable(this.currentFile));
        },

        // ==================== 壳子拖拽 ====================
        bodyMouseMove() {
            frmImportAICabinetBom.Body_MouseDown();
        },

        // ==================== 快速转换 ====================
        showQuickConvert() {
            if (!this.currentFile) return;
            this.showConfigSelect = true;
            this.result = null;
        },

        async doQuickConvert() {
            if (!this.currentFile || !this.selectedConfig) return;
            if (!await this._guardFileReadable()) return;

            // 从OSS加载完整配置（列表里只有摘要）
            let savedConfig;
            try {
                savedConfig = await ExcelMapperAPI.getConfig(this.selectedConfig);
            } catch (err) {
                ExcelMapperUtils.showError('加载配置失败: ' + err.message);
                return;
            }
            if (!savedConfig) {
                ExcelMapperUtils.showError('未找到配置: ' + this.selectedConfig);
                return;
            }

            // 进入配置向导并跳转到第4步，展示已保存的配置供预览
            this.showWizard = true;
            this.showConfigSelect = false;
            this.resetWizard();
            this.sheetWizardStates = {}; // 清除上次导入残留的Sheet状态，防止跨导入污染

            try {
                // 加载当前文件的预览数据；若保存的Sheet名不存在，自动检测最优Sheet
                var previewSheetName = savedConfig.baseline_sheet_name || savedConfig.sheet_name || null;
                var missingConfiguredSheet = false;
                var data;
                try {
                    data = await ExcelMapperAPI.preview(this.currentFile, previewSheetName);
                } catch (previewErr) {
                    // Sheet不存在时，自动检测并切换到最优Sheet
                    if (previewErr.message && (previewErr.message.includes('不存在') || previewErr.message.includes('not exist'))) {
                        missingConfiguredSheet = true;
                        try {
                            const detectResult = await ExcelMapperAPI.detectSheet(this.currentFile);
                            previewSheetName = (detectResult && detectResult.best_sheet) ? detectResult.best_sheet : null;
                            data = await ExcelMapperAPI.preview(this.currentFile, previewSheetName);
                        } catch (detectErr) {
                            throw detectErr;
                        }
                    } else {
                        throw previewErr;
                    }
                }
                this.previewData = data;

                if (data.sheets && data.sheets.length > 0) {
                    this.sheetList = data.sheets;
                    this.selectedSheet = data.current_sheet || data.sheets[0];
                    this._applyBaselineSheetName(savedConfig.baseline_sheet_name || savedConfig.sheet_name || this.selectedSheet);
                }

                if (missingConfiguredSheet) {
                    this.showWizard = false;
                    this.resetWizard();
                    ExcelMapperUtils.showWarning('当前文件与所选模板不适配：模板配置的 Sheet「' + (savedConfig.baseline_sheet_name || savedConfig.sheet_name || '') + '」在当前文件中不存在，请重新选择匹配模板。');
                    return;
                }

                // 根据新文件内容自适应调整行号（内容匹配）
                var adjustResult = this._adjustConfigForNewFile(savedConfig);
                var adjustedConfig = adjustResult.config;
                var formatWarnings = adjustResult.warnings;

                if (formatWarnings.length > 0) {
                    var warningLinesText = formatWarnings.map(function(w) { return '• ' + w; }).join('\n');
                    var warningLinesHtml = formatWarnings.map(function(w) { return '• ' + w; }).join('<br>');
                    var hasCritical = formatWarnings.some(function(w) { return w.indexOf('BOM表头行') >= 0 || w.indexOf('柜信息行') >= 0; });
                    if (hasCritical) {
                        this.showWizard = false;
                        this.resetWizard();
                        ExcelMapperUtils.showWarning('当前文件与所选模板不适配：\n' + warningLinesText + '\n\n请重新选择匹配模板后再导入。');
                        return;
                    }
                    var proceed = await ExcelMapperUtils.confirm({
                        message: '源文件部分格式关键词未匹配：<br>' + warningLinesHtml + '<br><br>不影响主要数据，可直接继续导入。',
                        title: '源文件变化',
                        confirmButtonText: '确认导入',
                        cancelButtonText: '重新上传',
                        type: 'warning'
                    });
                    if (!proceed) {
                        this.showWizard = false;
                        this.resetWizard();
                        return;
                    }
                }

                // 将调整后的配置应用到向导
                this.applyConfigToWizard(adjustedConfig);

                // 跳转到第4步供用户预览
                this.currentStep = 4;

                this._cacheBaselineWizardState();
            } catch (err) {
                if (err.message && (err.message.includes('不支持的文件格式') || err.message.includes('仅支持'))) {
                    ExcelMapperUtils.showWarning(err.message);
                } else {
                    ExcelMapperUtils.showError('加载预览失败: ' + err.message);
                }
            }
        },

        /**
         * 根据新文件内容自适应调整配置中的行号（内容匹配代替绝对行号）
         * 返回 { config, warnings } —— warnings 非空时表示格式关键词未匹配
         */
        _adjustConfigForNewFile(savedConfig) {
            if (!this.previewData || !this.previewData.rows || !this.previewData.rows.length) {
                return { config: savedConfig, warnings: [] };
            }

            var rows = this.previewData.rows;
            var config = JSON.parse(JSON.stringify(savedConfig));
            var normalizeCellText = this._normalizeCellText.bind(this);
            var extractBomColumnsFromRow = this._extractBomColumnsFromRow.bind(this);

            // === 1. 查找BOM表头行（按列名匹配，最可靠） ===
            var newBomRow = null;
            var oldBomRow = config.bom_header ? config.bom_header.row : null;

            if (config.bom_header && config.bom_header.columns) {
                var savedCols = config.bom_header.columns.map(function(c) { return normalizeCellText(c); }).filter(function(c) { return !!c; });
                if (savedCols.length > 0) {
                    var bestScore = 0;
                    for (var i = 0; i < rows.length; i++) {
                        var rowCells = rows[i].map(function(c) { return normalizeCellText(c); });
                        var matchCount = 0;
                        for (var k = 0; k < savedCols.length; k++) {
                            if (rowCells.indexOf(savedCols[k]) >= 0) matchCount++;
                        }
                        var score = matchCount / savedCols.length;
                        if (score > bestScore && score >= 0.5) {
                            bestScore = score;
                            newBomRow = i + 1;
                        }
                    }
                }
            }
            // 列名匹配失败时用BOM关键词匹配
            if (!newBomRow && config.bom_header && config.bom_header.keywords) {
                var keywords = config.bom_header.keywords.map(function(c) { return normalizeCellText(c); }).filter(function(c) { return !!c; });
                for (var i = 0; i < rows.length; i++) {
                    var rowStr = rows[i].map(function(c) { return normalizeCellText(c); }).join('');
                    var hasKw = false;
                    for (var k = 0; k < keywords.length; k++) {
                        if (rowStr.indexOf(keywords[k]) >= 0) { hasKw = true; break; }
                    }
                    if (hasKw) {
                        var firstCell = normalizeCellText(rows[i][0]);
                        if (firstCell === '' || firstCell.indexOf('序') >= 0) {
                            newBomRow = i + 1;
                            break;
                        }
                    }
                }
            }

            // === 2. 查找柜信息行（按关键词匹配） ===
            var newCabinetRow = null;
            var oldCabinetRow = config.cabinet ? config.cabinet.row : null;

            if (config.cabinet && config.cabinet.keyword) {
                var cabKeyword = normalizeCellText(config.cabinet.keyword);
                for (var i = 0; i < rows.length; i++) {
                    if (newBomRow && i + 1 >= newBomRow) break;
                    var rowStr = rows[i].map(function(c) { return normalizeCellText(c); }).join('');
                    if (rowStr.indexOf(cabKeyword) >= 0) {
                        newCabinetRow = i + 1;
                        break;
                    }
                }
            }

            // === 3. 查找分类行（按关键词匹配） ===
            var newCategoryRow = null;
            var oldCategoryRow = config.category ? config.category.row : null;

            if (config.category && config.category.keyword) {
                var catKeyword = normalizeCellText(config.category.keyword);
                var limit = newCabinetRow || newBomRow || rows.length;
                for (var i = 0; i < rows.length; i++) {
                    if (i + 1 >= limit) break;
                    var rowStr = rows[i].map(function(c) { return normalizeCellText(c); }).join('');
                    if (rowStr.indexOf(catKeyword) >= 0) {
                        newCategoryRow = i + 1;
                        break;
                    }
                }
            }

            // === 4. 计算偏移并调整行号 ===
            var generalOffset = 0;
            if (newBomRow && oldBomRow) {
                generalOffset = newBomRow - oldBomRow;
            }

            // === 5. 计算列偏移（通过BOM表头列名位置变化推断） ===
            var colOffset = 0;
            var newBomRowData = null;
            if (newBomRow && config.bom_header && config.bom_header.columns) {
                newBomRowData = rows[newBomRow - 1] || [];
                var newCells = newBomRowData.map(function(c) { return normalizeCellText(c); });
                var savedCols = config.bom_header.columns.map(function(c) { return normalizeCellText(c); });
                for (var sci = 0; sci < savedCols.length; sci++) {
                    var colName = normalizeCellText(savedCols[sci]);
                    if (!colName) continue;
                    var oldColIdx = -1;
                    if (config.bom_header.originalRow) {
                        for (var oi = 0; oi < config.bom_header.originalRow.length; oi++) {
                            var ov = normalizeCellText(config.bom_header.originalRow[oi]);
                            if (ov === colName) { oldColIdx = oi; break; }
                        }
                    }
                    if (oldColIdx < 0 && config.preview_rows && oldBomRow && config.preview_rows[oldBomRow - 1]) {
                        var oldRow = config.preview_rows[oldBomRow - 1];
                        for (var pi = 0; pi < oldRow.length; pi++) {
                            var pv = normalizeCellText(oldRow[pi]);
                            if (pv === colName) { oldColIdx = pi; break; }
                        }
                    }
                    if (oldColIdx < 0) continue;
                    var newColIdx = -1;
                    for (var ni = 0; ni < newCells.length; ni++) {
                        if (newCells[ni] === colName) { newColIdx = ni; break; }
                    }
                    if (newColIdx >= 0) {
                        colOffset = newColIdx - oldColIdx;
                        break;
                    }
                }
            }

            if (newBomRow && config.bom_header) {
                config.bom_header.row = newBomRow;
                if (newBomRowData && newBomRowData.length > 0) {
                    config.bom_header.columns = extractBomColumnsFromRow(newBomRowData);
                    config.bom_header.originalRow = newBomRowData;
                    var kwTokens = ['元件', '名称', '型号', '规格', '单位', '数量'];
                    var newKeywords = [];
                    newBomRowData.forEach(function(c) {
                        var cStr = normalizeCellText(c);
                        if (cStr && kwTokens.some(function(k) { return cStr.indexOf(k) >= 0; })) {
                            newKeywords.push(cStr);
                        }
                    });
                    if (newKeywords.length > 0) {
                        config.bom_header.keywords = newKeywords.slice(0, 3);
                    }
                }
                config.column_mapping = this._adjustColumnMappingForNewBomRow(
                    config.column_mapping,
                    newBomRowData,
                    colOffset
                );
            } else if (config.bom_header) {
                config.bom_header = null;
                config.column_mapping = {};
            }

            var cabinetOffset = (newCabinetRow && oldCabinetRow) ? (newCabinetRow - oldCabinetRow) : generalOffset;
            if (config.cabinet) {
                if (newCabinetRow) {
                    if (config.cabinet.row) config.cabinet.row = newCabinetRow;
                    if (config.cabinet.rows && config.cabinet.rows.length) {
                        config.cabinet.rows = config.cabinet.rows.map(function(r) { return r + cabinetOffset; });
                    }
                    if (config.cabinet.fieldMapping) {
                        var adjustedCabinet = this._adjustCabinetFieldMappingForNewFile(
                            config.cabinet.fieldMapping,
                            cabinetOffset,
                            colOffset
                        );
                        config.cabinet.fieldMapping = adjustedCabinet.fieldMapping;
                        config.cabinet.allFields = adjustedCabinet.allFields;
                        config.cabinet.matchedCols = adjustedCabinet.matchedCols;
                    } else {
                        config.cabinet.allFields = [];
                        config.cabinet.matchedCols = [];
                    }
                } else {
                    config.cabinet = null;
                }
            }

            if (config.category && config.category.row) {
                if (newCategoryRow) {
                    config.category.row = newCategoryRow;
                } else if (config.category.keyword) {
                    config.category = null;
                } else {
                    config.category.row += generalOffset;
                }
            }

            if (generalOffset !== 0 || cabinetOffset !== 0 || colOffset !== 0 || newBomRow !== oldBomRow || newCabinetRow !== oldCabinetRow) {
                console.log('快速导入自适应调整:', {
                    bom: oldBomRow + '->' + (config.bom_header ? config.bom_header.row : '?'),
                    cabinet: oldCabinetRow + '->' + (config.cabinet ? config.cabinet.row : '?'),
                    category: oldCategoryRow + '->' + (config.category ? config.category.row : '?'),
                    colOffset: colOffset
                });
            }

            var warnings = [];
            if (savedConfig.bom_header && savedConfig.bom_header.columns && savedConfig.bom_header.columns.filter(function(c) { return c && String(c).trim(); }).length > 0 && !newBomRow) {
                warnings.push('BOM表头行未找到（配置中的列名在当前文件中不存在）');
            }

            var hasCabKw = savedConfig.cabinet && savedConfig.cabinet.keyword && String(savedConfig.cabinet.keyword).trim();
            if (hasCabKw && !newCabinetRow) {
                warnings.push('柜信息行关键词「' + savedConfig.cabinet.keyword + '」在当前文件中未找到');
            }

            var hasCatKw = savedConfig.category && savedConfig.category.keyword && String(savedConfig.category.keyword).trim();
            if (hasCatKw && !newCategoryRow) {
                warnings.push('分类行关键词「' + savedConfig.category.keyword + '」在当前文件中未找到');
            }

            return { config: config, warnings: warnings };
        },

        _encodeBomColumnValue(name, actualIndex) {
            return JSON.stringify({ name: String(name), index: actualIndex });
        },

        _decodeBomColumnValue(value) {
            if (!value) return null;
            if (typeof value === 'object' && value.name !== undefined) {
                var objIndex = Number(value.index);
                return {
                    name: this._normalizeCellText(value.name),
                    index: Number.isInteger(objIndex) ? objIndex : null
                };
            }
            if (typeof value !== 'string') return null;

            try {
                var parsed = JSON.parse(value);
                if (parsed && typeof parsed === 'object' && parsed.name !== undefined) {
                    var parsedIndex = Number(parsed.index);
                    return {
                        name: this._normalizeCellText(parsed.name),
                        index: Number.isInteger(parsedIndex) ? parsedIndex : null
                    };
                }
            } catch (e) {}

            return {
                name: this._normalizeCellText(value),
                index: null
            };
        },

        _normalizeCellText(value) {
            if (value === null || value === undefined) return '';
            return String(value)
                .replace(/[\ufeff\u200b\u200c\u200d]/g, '')
                .replace(/\u00a0/g, ' ')
                .replace(/\u3000/g, ' ')
                .replace(/[\r\n\t]+/g, ' ')
                .trim();
        },

        _isMeaningfulCell(value) {
            return !!this._normalizeCellText(value);
        },

        _extractBomColumnsFromRow(rowData) {
            const columns = [];
            (rowData || []).forEach(cell => {
                if (cell === null || cell === undefined) return;
                const text = String(cell);
                if (this._isMeaningfulCell(text)) {
                    columns.push(text);
                }
            });
            return columns;
        },

        _buildBomColumnsWithIndex(columns, originalRow) {
            if (!columns) return [];
            const row = originalRow || [];

            return columns.map((col, idx) => {
                let actualIndex = idx;
                if (row.length > 0) {
                    let nonEmptyCount = 0;
                    for (let i = 0; i < row.length; i++) {
                        if (this._isMeaningfulCell(row[i])) {
                            if (nonEmptyCount === idx) {
                                actualIndex = i;
                                break;
                            }
                            nonEmptyCount++;
                        }
                    }
                }
                const name = this._normalizeCellText(col);
                if (!name) return null;
                const letter = ExcelMapperUtils.indexToColumnLetter(actualIndex);
                return {
                    name: name,
                    index: actualIndex,
                    value: this._encodeBomColumnValue(name, actualIndex),
                    display: `${name} - ${letter}列`
                };
            }).filter(Boolean);
        },

        _findBomColumnOption(mappedValue, options) {
            if (!mappedValue) return null;
            const decoded = this._decodeBomColumnValue(mappedValue);
            const bomOptions = options || this.bomColumnsWithIndex || [];
            if (!decoded) return null;
            const decodedName = this._normalizeCellText(decoded.name);

            if (decoded.index !== null) {
                const exactMatch = bomOptions.find(opt => this._normalizeCellText(opt.name) === decodedName && opt.index === decoded.index);
                if (exactMatch) return exactMatch;
            }

            return bomOptions.find(opt => this._normalizeCellText(opt.name) === decodedName) || null;
        },

        _adjustColumnMappingForNewBomRow(columnMapping, newOriginalRow, colOffset) {
            const adjusted = {};
            const row = newOriginalRow || [];
            const newColumns = this._extractBomColumnsFromRow(row);
            const newOptions = this._buildBomColumnsWithIndex(newColumns, row);

            Object.keys(columnMapping || {}).forEach(stdCol => {
                const mappedValue = columnMapping[stdCol];

                if (!mappedValue) {
                    adjusted[stdCol] = '';
                    return;
                }

                const decoded = this._decodeBomColumnValue(mappedValue);
                if (decoded && decoded.index !== null) {
                    const shiftedIndex = decoded.index + colOffset;
                    if (shiftedIndex >= 0 && shiftedIndex < row.length && this._isMeaningfulCell(row[shiftedIndex])) {
                        adjusted[stdCol] = this._encodeBomColumnValue(this._normalizeCellText(row[shiftedIndex]), shiftedIndex);
                        return;
                    }
                }

                const matchedOption = this._findBomColumnOption(mappedValue, newOptions);
                adjusted[stdCol] = matchedOption ? matchedOption.value : '';
            });

            return adjusted;
        },

        _getCabinetFieldSynonyms(field) {
            const fieldSynonyms = {
                '柜号': ['柜号', '箱柜柜号', '设备编号', '编号', '设备代号', '箱柜编号', '产品编号', '柜(箱)编号'],
                '型号': ['型号', '箱柜型号', '规格型号', '型号规格', '设备规格', '设备型号'],
                '名称': ['名称', '箱柜名称', '柜名', '设备名称', '产品名称', '柜(箱)名称'],
                '备注': ['备注', '说明'],
                '尺寸': ['尺寸', '外形尺寸', '规格'],
                '数量': ['数量', '台数'],
                '单位': ['单位', '计量单位'],
                '图号': ['图号', 'CAD图号', '图纸编号', '图纸号']
            };
            return fieldSynonyms[field] || [field];
        },

        _isCabinetFieldLabelText(text) {
            const value = String(text || '').trim();
            if (!value) return false;
            const normalizedValue = value.replace(/\s+/g, '');
            return this.cabinetFields.some(field => {
                return this._getCabinetFieldSynonyms(field).some(syn => {
                    const normalizedSyn = String(syn || '').replace(/\s+/g, '');
                    return normalizedValue === normalizedSyn || normalizedValue.indexOf(normalizedSyn) >= 0;
                });
            });
        },

        _extractCabinetFieldValueByPosition(field, rowIndex, colIndex) {
            if (!this.previewData || !this.previewData.rows || !rowIndex || !colIndex) return '';
            const rowData = this.previewData.rows[rowIndex - 1] || [];
            if (!rowData.length) return '';

            const cellValue = rowData[colIndex - 1];
            const cellText = cellValue ? String(cellValue).trim() : '';
            const nextValue = colIndex < rowData.length ? rowData[colIndex] : null;
            const nextText = nextValue ? String(nextValue).trim() : '';

            if (cellText.indexOf('：') >= 0 || cellText.indexOf(':') >= 0) {
                const afterColon = cellText.replace('：', ':').split(':').slice(1).join(':').trim();
                if (afterColon && !this._isCabinetFieldLabelText(afterColon)) {
                    return afterColon;
                }
                if (nextText && !this._isCabinetFieldLabelText(nextText)) {
                    return nextText;
                }
            }

            const synonyms = this._getCabinetFieldSynonyms(field);
            for (let i = 0; i < synonyms.length; i++) {
                const syn = String(synonyms[i] || '').trim();
                if (!syn) continue;
                const synIndex = cellText.indexOf(syn);
                if (synIndex >= 0) {
                    const tail = cellText.substring(synIndex + syn.length).replace(/^[：:]/, '').trim();
                    if (tail && !this._isCabinetFieldLabelText(tail)) {
                        return tail;
                    }
                    if (nextText && !this._isCabinetFieldLabelText(nextText)) {
                        return nextText;
                    }
                }
            }

            if (cellText && !this._isCabinetFieldLabelText(cellText)) {
                return cellText;
            }

            if (nextText && !this._isCabinetFieldLabelText(nextText)) {
                return nextText;
            }

            return '';
        },

        _adjustCabinetFieldMappingForNewFile(fieldMapping, cabinetOffset, colOffset) {
            const adjustedFieldMapping = {};
            const allFields = [];
            const matchedCols = [];

            Object.keys(fieldMapping || {}).forEach(field => {
                const mapping = fieldMapping[field] || {};
                const nextRow = mapping.row ? (mapping.row + cabinetOffset) : null;
                const rawNextCol = mapping.col ? (mapping.col + colOffset) : null;
                const nextCol = rawNextCol && rawNextCol > 0 ? rawNextCol : null;
                const nextValue = this._extractCabinetFieldValueByPosition(field, nextRow, nextCol);

                adjustedFieldMapping[field] = {
                    value: nextValue,
                    row: nextRow,
                    col: nextCol
                };

                if (nextCol) {
                    matchedCols.push(nextCol);
                }
                if (nextValue) {
                    allFields.push(field + ':' + nextValue);
                }
            });

            return {
                fieldMapping: adjustedFieldMapping,
                allFields: allFields,
                matchedCols: Array.from(new Set(matchedCols))
            };
        },

        _validateFinalImportConfig() {
            const effectiveConfig = this._buildEffectiveConfig();
            const errors = [];
            if (!(effectiveConfig.bom_header && effectiveConfig.bom_header.row)) {
                errors.push('BOM表头行必选');
            }

            const cabinetField = (((effectiveConfig.cabinet || {}).fieldMapping || {})['柜号']);
            const cabinetValue = cabinetField && cabinetField.value ? String(cabinetField.value).trim() : '';
            if (!cabinetValue || cabinetValue === '(空)' || cabinetValue === '(待填充)') {
                errors.push('柜号必填');
            }

            if (errors.length > 0) {
                ExcelMapperUtils.showError(errors.join('；'));
                return false;
            }

            return true;
        },

        _getBaselineSheetName(config) {
            const cfg = config || {};
            return cfg.baseline_sheet_name || cfg.sheet_name || '';
        },

        _applyBaselineSheetName(sheetName) {
            const normalizedName = sheetName || '';
            this.baselineSheetName = normalizedName;
            this.config.baseline_sheet_name = normalizedName || null;
            this.config.sheet_name = normalizedName || null;
        },

        _cacheBaselineWizardState() {
            const baselineSheetName = this.baselineSheetName || this._getBaselineSheetName(this.config);
            if (!baselineSheetName) return;
            this.sheetWizardStates = {};
            this.sheetWizardStates[baselineSheetName] = this._snapshotWizardState();
        },

        _restoreBaselineWizardState() {
            const baselineSheetName = this.baselineSheetName || this._getBaselineSheetName(this.config);
            if (!baselineSheetName) return false;
            const state = this.sheetWizardStates[baselineSheetName];
            if (!state) return false;
            this._restoreWizardState(state);
            this._applyBaselineSheetName(baselineSheetName);
            return true;
        },

        _isCurrentSheetEditable() {
            return !this.baselineSheetName || !this.selectedSheet || this.selectedSheet === this.baselineSheetName;
        },

        _ensureCurrentSheetEditable() {
            if (this._isCurrentSheetEditable()) {
                return true;
            }
            ExcelMapperUtils.showWarning('当前 Sheet 仅用于预览。若要在此 Sheet 上重新标记，请先点击“设为基准 Sheet”。');
            return false;
        },

        _buildEffectiveConfig(overrides) {
            const baselineSheetName = this.baselineSheetName || this._getBaselineSheetName(this.config) || this.selectedSheet || null;
            let state = null;

            if (baselineSheetName) {
                if (this.selectedSheet === baselineSheetName) {
                    state = this._snapshotWizardState();
                } else {
                    state = this.sheetWizardStates[baselineSheetName] || null;
                }
            }

            const effectiveConfig = state && state.config
                ? JSON.parse(JSON.stringify(state.config))
                : JSON.parse(JSON.stringify(this.config));

            effectiveConfig.column_mapping = state && state.columnMapping
                ? JSON.parse(JSON.stringify(state.columnMapping))
                : { ...this.columnMapping };

            effectiveConfig.baseline_sheet_name = baselineSheetName;
            effectiveConfig.sheet_name = baselineSheetName;

            return Object.assign(effectiveConfig, overrides || {});
        },

        setCurrentSheetAsBaseline() {
            if (!this.selectedSheet) return;
            if (this.selectedSheet === this.baselineSheetName) {
                ExcelMapperUtils.showInfo('当前 Sheet 已是基准 Sheet');
                return;
            }

            this.sheetWizardStates = {};
            this.resetWizard();
            this._applyBaselineSheetName(this.selectedSheet);
            this.result = null;
            ExcelMapperUtils.showSuccess('已切换基准 Sheet，请在当前 Sheet 重新标记。');
        },

        // ==================== 配置向导 ====================
        _snapshotWizardState() {
            return {
                currentStep: this.currentStep,
                selectedRow: this.selectedRow,
                selectedCell: this.selectedCell ? { ...this.selectedCell } : null,
                previewData: this.previewData ? JSON.parse(JSON.stringify(this.previewData)) : null,
                config: JSON.parse(JSON.stringify(this.config)),
                steps: JSON.parse(JSON.stringify(this.steps)),
                cabinetFieldMapping: JSON.parse(JSON.stringify(this.cabinetFieldMapping)),
                columnMapping: JSON.parse(JSON.stringify(this.columnMapping))
            };
        },

        _restoreWizardState(state) {
            if (!state) return;

            this.currentStep = state.currentStep || 1;
            this.selectedRow = (typeof state.selectedRow === 'number') ? state.selectedRow : null;

            this.selectedCell = state.selectedCell || null;

            if (state.config) {
                this.config = JSON.parse(JSON.stringify(state.config));
                this.baselineSheetName = this._getBaselineSheetName(state.config) || this.baselineSheetName || '';
            }
            if (state.steps) {
                this.steps = JSON.parse(JSON.stringify(state.steps));
            }

            this.cabinetFields.forEach(f => {
                const m = state.cabinetFieldMapping && state.cabinetFieldMapping[f]
                    ? state.cabinetFieldMapping[f]
                    : { value: '', row: null, col: null };
                this.$set(this.cabinetFieldMapping, f, { value: m.value || '', row: m.row || null, col: m.col || null });
            });

            Object.keys(this.columnMapping).forEach(k => this.$delete(this.columnMapping, k));
            if (state.columnMapping) {
                Object.keys(state.columnMapping).forEach(k => this.$set(this.columnMapping, k, state.columnMapping[k]));
            }
        },

        applyConfigToWizard(appliedConfig) {
            const config = JSON.parse(JSON.stringify(appliedConfig || {}));
            const baselineSheetName = this._getBaselineSheetName(config) || this.selectedSheet || null;

            this.resetWizard();
            this._applyBaselineSheetName(baselineSheetName);

            this.config.category = config.category || null;
            this.config.cabinet = config.cabinet || null;
            this.config.bom_header = config.bom_header || null;
            this.config.column_mapping = JSON.parse(JSON.stringify(config.column_mapping || {}));
            this.config.skip_row_keywords = Array.isArray(config.skip_row_keywords)
                ? config.skip_row_keywords.slice()
                : [...this.defaultSkipKeywords];
            this.config.cabinet_start_keywords = Array.isArray(config.cabinet_start_keywords)
                ? config.cabinet_start_keywords.slice()
                : [];
            this.config.baseline_sheet_name = baselineSheetName || null;
            this.config.sheet_name = baselineSheetName || null;
            if (typeof config.apply_all_sheets === 'boolean') {
                this.config.apply_all_sheets = config.apply_all_sheets;
            }

            if (this.config.category) {
                this.steps[0].value = this.config.category;
                this.steps[0].displayValue = `第${this.config.category.row}行`;
                if (this.previewData && this.previewData.rows && this.config.category.row) {
                    const categoryRowData = this.previewData.rows[this.config.category.row - 1] || [];
                    this.steps[0].matchedValue = categoryRowData.filter(c => c).join(' | ');
                }
            } else {
                this.steps[0].skipped = true;
                this.steps[0].displayValue = '已跳过';
            }

            this.cabinetFields.forEach(field => {
                const mapping = (((this.config.cabinet || {}).fieldMapping) || {})[field] || { value: '', row: null, col: null };
                const displayValue = mapping.value || ((mapping.row && mapping.col) ? '(待填充)' : '');
                this.$set(this.cabinetFieldMapping, field, {
                    value: displayValue,
                    row: mapping.row || null,
                    col: mapping.col || null
                });
            });

            if (this.config.cabinet) {
                const cabinetMatchedFields = this.cabinetFields
                    .map(field => {
                        const mapping = this.cabinetFieldMapping[field];
                        if (!mapping || !mapping.value || mapping.value === '(待填充)' || mapping.value === '(空)') return '';
                        return `${field}:${mapping.value}`;
                    })
                    .filter(Boolean);
                this.steps[1].value = this.config.cabinet;
                this.steps[1].displayValue = `已匹配 ${cabinetMatchedFields.length} 个字段`;
                this.steps[1].matchedValue = cabinetMatchedFields.join(' | ');
            }

            if (this.config.bom_header) {
                const bomCols = this.config.bom_header.columns || [];
                this.steps[2].value = this.config.bom_header;
                this.steps[2].displayValue = `第${this.config.bom_header.row}行，共${bomCols.length}列`;
                this.steps[2].matchedValue = bomCols.slice(0, 6).join(' | ');
            }

            Object.keys(this.columnMapping).forEach(k => this.$delete(this.columnMapping, k));
            Object.keys(this.config.column_mapping || {}).forEach(k => this.$set(this.columnMapping, k, this.config.column_mapping[k]));

            if ((this.config.skip_row_keywords && this.config.skip_row_keywords.length > 0) ||
                (this.config.cabinet_start_keywords && this.config.cabinet_start_keywords.length > 0)) {
                this.steps[3].value = true;
                this.steps[3].matchedValue = (this.config.skip_row_keywords || []).join(' | ');
            }
        },

        // ==================== Sheet 切换 ====================
        async startWizard() {
            if (!this.currentFile) return;
            if (!await this._guardFileReadable()) return;

            this.showWizard = true;
            this.showConfigSelect = false;
            this.sheetWizardStates = {};
            this.baselineSheetName = '';
            this.resetWizard();

            try {
                let targetSheet = null;
                try {
                    const detectResult = await ExcelMapperAPI.detectSheet(this.currentFile);
                    if (detectResult && detectResult.best_sheet) {
                        targetSheet = detectResult.best_sheet;
                    }
                } catch (e) {}

                const data = await ExcelMapperAPI.preview(this.currentFile, targetSheet);
                this.previewData = data;

                if (data.sheets && data.sheets.length > 0) {
                    this.sheetList = data.sheets;
                    this.selectedSheet = data.current_sheet || data.sheets[0];
                    this._applyBaselineSheetName(this.selectedSheet);
                } else {
                    this.sheetList = [];
                    this.selectedSheet = '';
                    this._applyBaselineSheetName(null);
                }
            } catch (err) {
                if (err.message && (err.message.includes('不支持的文件格式') || err.message.includes('仅支持'))) {
                    ExcelMapperUtils.showWarning(err.message);
                } else if (await this._isFileCauseError(err)) {
                    this.showWizard = false;
                    this.resetWizard();
                    ExcelMapperUtils.showWarning('源文件已变化或被占用，请重新上传文件后再操作。');
                    this.removeFile();
                } else {
                    ExcelMapperUtils.showError('预览失败: ' + err.message);
                }
            }
        },

        async switchSheet(name) {
            if (name === this.selectedSheet) return;

            if (this._isCurrentSheetEditable()) {
                this._cacheBaselineWizardState();
            }

            try {
                const data = await ExcelMapperAPI.preview(this.currentFile, name);
                this.previewData = data;

                if (data.sheets && data.sheets.length > 0) {
                    this.sheetList = data.sheets;
                }

                const targetSheet = data.current_sheet || name;
                this.selectedSheet = targetSheet;

                if (targetSheet === this.baselineSheetName && this._restoreBaselineWizardState()) {
                    this.result = null;
                } else {
                    this.resetWizard();
                    this._applyBaselineSheetName(this.baselineSheetName || null);
                    this.result = null;
                }
            } catch (err) {
                ExcelMapperUtils.showError('切换Sheet失败: ' + err.message);
            }
        },

        // ==================== 单元格点击处理 ====================
        cellClicked(row, col) {
            if (!this._ensureCurrentSheetEditable()) return;

            const cell = this.previewData.rows[row][col] || '';
            const rowData = this.previewData.rows[row];

            switch (this.currentStep) {
                case 1:
                    this.handleCategoryRowClick(row, col, rowData, cell);
                    break;
                case 2:
                    this.handleCabinetRowClick(row, col, rowData, cell);
                    break;
                case 3:
                    this.handleBomHeaderClick(row, col, rowData);
                    break;
                case 4:
                    this.handleSkipRowClick(cell);
                    break;
            }
        },

        handleCategoryRowClick(row, col, rowData, cell) {
            this.steps[0].skipped = false;

            const nonEmptyCols = [];
            for (let i = 0; i < rowData.length; i++) {
                if (rowData[i] && String(rowData[i]).trim()) {
                    nonEmptyCols.push(i);
                }
            }

            const clickedValue = cell ? String(cell).trim() : '';
            const catKeyword = ExcelMapperUtils.findKeywordInRow(rowData, ['分类名称', '分类']);

            let catValue = clickedValue;
            if (catKeyword && clickedValue.includes(catKeyword)) {
                const extracted = ExcelMapperUtils.extractValueFromRow(rowData, col, ['分类名称', '分类']);
                if (extracted) catValue = extracted;
            }

            this.config.category = {
                keyword: catKeyword || '',
                keyword_col: col + 1,
                value_col: col + 1,
                row: row + 1,
                non_empty_cols: nonEmptyCols
            };
            this.steps[0].value = this.config.category;
            this.steps[0].displayValue = `第${row + 1}行`;
            this.steps[0].matchedValue = catValue || rowData.filter(c => c).join(' | ');
            this.selectedRow = row;
        },

        handleCabinetRowClick(row, col, rowData, cell) {
            if (this.activeCabinetField) {
                const cellValue = cell ? String(cell).trim() : '';
                let displayValue = cellValue;

                if (cellValue && (cellValue.includes('：') || cellValue.includes(':'))) {
                    const parts = cellValue.replace('：', ':').split(':');
                    if (parts.length >= 2) {
                        displayValue = parts.slice(1).join(':').trim();
                    }
                }

                this.$set(this.cabinetFieldMapping, this.activeCabinetField, {
                    value: displayValue || '(待填充)',
                    row: row + 1,
                    col: col + 1
                });

                this.activeCabinetField = null;
                this.updateCabinetConfig();
                this.selectedRow = row;
            } else {
                this.autoMatchCabinetFields(row, rowData);
                this.updateCabinetConfig();
                this.selectedRow = row;
            }
        },

        handleBomHeaderClick(row, col, rowData) {
            const bomKeywords = [];
            rowData.forEach(c => {
                const cStr = this._normalizeCellText(c);
                if (cStr && ['元件', '名称', '型号', '规格', '单位', '数量'].some(k => cStr.includes(k))) {
                    bomKeywords.push(cStr);
                }
            });

            const bomCols = (rowData || []).filter(c => this._isMeaningfulCell(c)).map(c => String(c));
            this.config.bom_header = {
                row: row + 1,
                keywords: bomKeywords.length > 0 ? bomKeywords.slice(0, 3) : ['元件名称'],
                columns: bomCols,
                originalRow: rowData
            };
            this.steps[2].value = this.config.bom_header;
            this.steps[2].displayValue = `第${row + 1}行，共${bomCols.length}列`;
            this.steps[2].matchedValue = bomCols.slice(0, 6).join(' | ');
            this.selectedRow = row;

            this.autoMatchColumns();
        },

        handleSkipRowClick(cell) {
            const clickedCell = cell ? String(cell).trim() : '';
            if (!clickedCell) return;

            if (this.step4ClickTarget === 'cabinet_end') {
                const existingIdx = this.config.cabinet_start_keywords.indexOf(clickedCell);
                if (existingIdx >= 0) {
                    this.config.cabinet_start_keywords.splice(existingIdx, 1);
                } else {
                    this.config.cabinet_start_keywords.push(clickedCell);
                }
            } else {
                const existingIdx = this.config.skip_row_keywords.indexOf(clickedCell);
                if (existingIdx >= 0) {
                    this.config.skip_row_keywords.splice(existingIdx, 1);
                } else {
                    this.config.skip_row_keywords.push(clickedCell);
                }
            }

            if (this.config.skip_row_keywords.length > 0 || this.config.cabinet_start_keywords.length > 0) {
                this.steps[3].value = true;
                this.steps[3].matchedValue = this.config.skip_row_keywords.join(' | ');
            } else {
                this.steps[3].value = null;
                this.steps[3].matchedValue = '';
            }
        },

        // ==================== 自动匹配 ====================
        autoMatchCabinetFields(row, rowData) {
            const fieldSynonyms = {
                '柜号': ['柜号', '箱柜柜号', '设备编号', '编号', '设备代号', '箱柜编号', '产品编号', '柜(箱)编号'],
                '型号': ['型号', '箱柜型号', '规格型号', '型号规格', '设备规格', '设备型号'],
                '名称': ['名称', '箱柜名称', '柜名', '设备名称', '产品名称', '柜(箱)名称'],
                '备注': ['备注', '说明'],
                '尺寸': ['尺寸', '外形尺寸', '规格'],
                '数量': ['数量', '台数'],
                '单位': ['单位', '计量单位'],
                '图号': ['图号', 'CAD图号', '图纸编号', '图纸号']
            };

            const matchesKeyword = (text, keyword) => {
                const textNoSpace = text.replace(/\s+/g, '');
                const keywordNoSpace = keyword.replace(/\s+/g, '');
                return textNoSpace.includes(keywordNoSpace);
            };

            const allSynonyms = [];
            for (const key in fieldSynonyms) {
                if (Object.prototype.hasOwnProperty.call(fieldSynonyms, key)) {
                    const arr = fieldSynonyms[key] || [];
                    for (let ai = 0; ai < arr.length; ai++) {
                        allSynonyms.push(arr[ai]);
                    }
                }
            }
            const isLikelyFieldLabel = (text) => {
                const t = String(text || '').trim();
                if (!t) return false;
                return allSynonyms.some(s => matchesKeyword(t, s));
            };

            const isValidCandidate = (field, candidate) => {
                const val = String(candidate || '').trim();
                if (!val) return false;
                if (isLikelyFieldLabel(val)) return false;

                // "数量（台）" 这类标签不是数量值，数量值必须含数字
                if (field === '数量') {
                    if (/^[（(].*[）)]$/.test(val)) return false;
                    if (!/\d/.test(val)) return false;
                }
                return true;
            };

            for (const field of this.cabinetFields) {
                const synonyms = fieldSynonyms[field] || [field];
                let found = false;

                for (let i = 0; i < rowData.length; i++) {
                    const cellStr = rowData[i] ? String(rowData[i]).trim() : '';
                    if (!cellStr) continue;

                    for (const syn of synonyms) {
                        if (matchesKeyword(cellStr, syn)) {
                            let value = '';

                            if (cellStr.includes('：') || cellStr.includes(':')) {
                                const parts = cellStr.split(/[：:]/);
                                if (parts.length >= 2 && parts[1].trim() && isValidCandidate(field, parts[1].trim())) {
                                    value = parts[1].trim();
                                    this.$set(this.cabinetFieldMapping, field, { value, row: row + 1, col: i + 1 });
                                    found = true;
                                    break;
                                } else if (i + 1 < rowData.length && rowData[i + 1]) {
                                    const nextVal = String(rowData[i + 1]).trim();
                                    if (isValidCandidate(field, nextVal)) {
                                        value = nextVal;
                                        this.$set(this.cabinetFieldMapping, field, { value, row: row + 1, col: i + 2 });
                                        found = true;
                                        break;
                                    }
                                }
                                // 关键字找到但值为空，仍然标记字段位置（值为空占位）
                                if (!found) {
                                    this.$set(this.cabinetFieldMapping, field, { value: '(待填充)', row: row + 1, col: i + 1, isLabel: true });
                                    found = true;
                                    break;
                                }
                            } else {
                                const synIndex = cellStr.indexOf(syn);
                                if (synIndex >= 0) {
                                    const tail = cellStr.substring(synIndex + syn.length).replace(/^[：:]/, '').trim();
                                    if (tail && isValidCandidate(field, tail)) {
                                        value = tail;
                                        this.$set(this.cabinetFieldMapping, field, { value, row: row + 1, col: i + 1 });
                                        found = true;
                                        break;
                                    }
                                }

                                if (!found && i + 1 < rowData.length && rowData[i + 1]) {
                                    const nextValue = String(rowData[i + 1]).trim();
                                    const isNextFieldName = allSynonyms.some(s => matchesKeyword(nextValue, s));
                                    if (nextValue && !isNextFieldName && isValidCandidate(field, nextValue)) {
                                        value = nextValue;
                                        this.$set(this.cabinetFieldMapping, field, { value, row: row + 1, col: i + 2 });
                                        found = true;
                                        break;
                                    }
                                }

                                // 关键字找到但值为空，仍然标记字段位置（值为空占位）
                                if (!found) {
                                    // 值列应该是关键字的下一列
                                    this.$set(this.cabinetFieldMapping, field, { value: '(待填充)', row: row + 1, col: i + 2, isLabel: true });
                                    found = true;
                                    break;
                                }
                            }
                        }
                    }
                    if (found) break;
                }
            }
        },

        updateCabinetConfig() {
            const allFields = [];
            const rows = new Set();
            const matchedCols = [];

            for (const field of this.cabinetFields) {
                const mapping = this.cabinetFieldMapping[field];
                if (mapping && mapping.value && mapping.value !== '(待填充)') {
                    allFields.push(`${field}:${mapping.value}`);
                    if (mapping.row) rows.add(mapping.row);
                    if (mapping.col) matchedCols.push(mapping.col);
                } else if (mapping && mapping.col) {
                    // 字段有位置但没有实际值，仍记录列位置（用于后续自动取值）
                    if (mapping.row) rows.add(mapping.row);
                    if (mapping.col) matchedCols.push(mapping.col);
                }
            }

            if (allFields.length > 0) {
                const sortedRows = [...rows].sort((a, b) => a - b);

                // 过滤掉远离柜信息主行的行（如总计行）
                // 只保留与主行相邻的行（间距不超过5行），避免远端行干扰后端多行柜检测
                const MAX_CAB_ROW_GAP = 5;
                var primaryCabRow = null;
                var cabRowMapping = this.cabinetFieldMapping['柜号'];
                if (cabRowMapping && cabRowMapping.row) {
                    primaryCabRow = cabRowMapping.row;
                }
                if (!primaryCabRow) {
                    primaryCabRow = sortedRows[0];
                }
                var adjacentRows = sortedRows.filter(function(r) {
                    return Math.abs(r - primaryCabRow) <= MAX_CAB_ROW_GAP;
                });
                if (adjacentRows.length === 0) adjacentRows = [primaryCabRow];

                const fieldMappingCopy = {};

                for (const field of this.cabinetFields) {
                    const m = this.cabinetFieldMapping[field];
                    if (m) {
                        var cleanValue = (m.value === '(待填充)' || m.value === '(空)') ? '' : (m.value || '');
                        fieldMappingCopy[field] = {
                            value: cleanValue,
                            row: m.row || null,
                            col: m.col || null
                        };
                    }
                }

                let keyword = '柜号';
                const cabMapping = this.cabinetFieldMapping['柜号'];
                if (cabMapping && cabMapping.row && this.previewData && this.previewData.rows) {
                    const rowData = this.previewData.rows[cabMapping.row - 1];
                    if (rowData) {
                        const identifyKeywords = [
                            '台号', '柜号', '箱柜', '产品名称', '产品编号',
                            '设备编号', '型号', '配电箱', '配电柜'
                        ];
                        for (const cell of rowData) {
                            if (cell) {
                                const cellStr = String(cell).trim();
                                for (const kw of identifyKeywords) {
                                    if (cellStr.includes(kw)) {
                                        keyword = kw;
                                        break;
                                    }
                                }
                                if (keyword !== '柜号') break;
                            }
                        }
                    }
                }

                this.config.cabinet = {
                    keyword: keyword,
                    row: adjacentRows[0],
                    rows: adjacentRows,
                    allFields: allFields,
                    fieldMapping: fieldMappingCopy,
                    matchedCols: matchedCols
                };
                this.steps[1].value = this.config.cabinet;
                this.steps[1].displayValue = `已匹配 ${allFields.length} 个字段`;
                this.steps[1].matchedValue = allFields.join(' | ');
            } else {
                this.config.cabinet = null;
                this.steps[1].value = null;
                this.steps[1].displayValue = '点击表格选择柜信息行';
                this.steps[1].matchedValue = '';
            }
        },

        // ==================== AI自动识别 ====================
        async runAiAutoMark() {
            if (!this.currentFile || this.aiAnalyzing) return;
            if (!this._ensureCurrentSheetEditable()) return;
            this.aiAnalyzing = true;
            try {
                const resp = await ExcelMapperAPI.wizardAiAnalyze(this.currentFile, this.selectedSheet || null);
                const r = resp.result;
                if (!r) {
                    ExcelMapperUtils.showError('AI未返回有效结果');
                    return;
                }

                // 应用 分类行
                if (r.category_row && this.previewData && this.previewData.rows) {
                    const rowIdx = r.category_row - 1;
                    const rowData = this.previewData.rows[rowIdx] || [];
                    const categoryKeywords = ['分类名称', '分类'];
                    let keywordCol = 1;
                    let valueCol = 1;
                    let categoryValue = '';

                    for (let i = 0; i < rowData.length; i++) {
                        const cellStr = rowData[i] ? String(rowData[i]).trim() : '';
                        if (!cellStr) continue;

                        const matchedKeyword = categoryKeywords.find(k => cellStr.includes(k));
                        if (!matchedKeyword) continue;

                        keywordCol = i + 1;

                        // 形如“分类名称：CMD190”时，值就在当前列
                        if (cellStr.includes('：') || cellStr.includes(':')) {
                            const parts = cellStr.replace('：', ':').split(':');
                            const afterColon = parts.slice(1).join(':').trim();
                            if (afterColon) {
                                valueCol = i + 1;
                                categoryValue = afterColon;
                                break;
                            }
                        }

                        // 常见格式：A列是“分类名称：”，B列是真实分类值
                        for (let j = i + 1; j < rowData.length; j++) {
                            const nextVal = rowData[j] ? String(rowData[j]).trim() : '';
                            if (nextVal) {
                                valueCol = j + 1;
                                categoryValue = nextVal;
                                break;
                            }
                        }
                        break;
                    }

                    // 回退：未找到关键词时，取首个非空单元格作为分类值
                    if (!categoryValue) {
                        for (let i = 0; i < rowData.length; i++) {
                            const v = rowData[i] ? String(rowData[i]).trim() : '';
                            if (v) {
                                valueCol = i + 1;
                                keywordCol = i + 1;
                                categoryValue = v;
                                break;
                            }
                        }
                    }

                    this.config.category = {
                        keyword: '分类名称',
                        keyword_col: keywordCol,
                        value_col: valueCol,
                        row: r.category_row,
                        non_empty_cols: rowData.map((c, i) => c ? i : -1).filter(i => i >= 0)
                    };
                    this.steps[0].skipped = false;
                    this.steps[0].value = this.config.category;
                    this.steps[0].displayValue = `第${r.category_row}行`;
                    this.steps[0].matchedValue = categoryValue || rowData.filter(c => c).join(' | ');
                }

                // 应用 柜信息行（支持多行柜信息，逐行自动匹配）
                if (r.cabinet_rows && r.cabinet_rows.length > 0 && this.previewData) {
                    const uniqueRows = Array.from(new Set(r.cabinet_rows))
                        .filter(n => Number.isInteger(n) && n > 0)
                        .sort((a, b) => a - b);

                    uniqueRows.forEach((rowNo) => {
                        const cabinetRowIdx = rowNo - 1;
                        const cabinetRowData = this.previewData.rows[cabinetRowIdx] || [];
                        this.autoMatchCabinetFields(cabinetRowIdx, cabinetRowData);
                    });
                    this.updateCabinetConfig();
                }

                // 应用 BOM表头行
                if (r.bom_header_row && this.previewData && this.previewData.rows) {
                    const bomRowIdx = r.bom_header_row - 1;
                    const bomRowData = this.previewData.rows[bomRowIdx] || [];
                    const bomCols = (bomRowData || []).filter(c => this._isMeaningfulCell(c)).map(c => String(c));
                    const bomKeywords = bomRowData
                        .map(c => this._normalizeCellText(c))
                        .filter(c => c && ['元件', '名称', '型号', '规格', '单位', '数量'].some(k => c.includes(k)));
                    this.config.bom_header = {
                        row: r.bom_header_row,
                        keywords: bomKeywords.length > 0 ? bomKeywords.slice(0, 3) : ['元件名称'],
                        columns: bomCols,
                        originalRow: bomRowData
                    };
                    this.steps[2].value = this.config.bom_header;
                    this.steps[2].displayValue = `第${r.bom_header_row}行，共${bomCols.length}列`;
                    this.steps[2].matchedValue = bomCols.slice(0, 6).join(' | ');
                    this.autoMatchColumns();
                }

                // 应用 过滤关键词（合并默认关键词，避免AI返回不全时丢失默认项）
                const mergedSkipKeywords = Array.from(new Set([
                    ...(this.defaultSkipKeywords || []),
                    ...((r.skip_keywords && r.skip_keywords.length > 0) ? r.skip_keywords : [])
                ])).filter(k => !!k);
                if (mergedSkipKeywords.length > 0) {
                    this.config.skip_row_keywords = mergedSkipKeywords;
                    this.steps[3].value = this.config.skip_row_keywords;
                    this.steps[3].matchedValue = this.config.skip_row_keywords.join(' | ');
                }

                // 应用 柜结束关键词
                if (r.cabinet_end_keywords && r.cabinet_end_keywords.length > 0) {
                    this.config.cabinet_start_keywords = r.cabinet_end_keywords.slice();
                }

                ExcelMapperUtils.showSuccess('AI识别完成，请检查各步骤结果后继续');
                // 如果所有关键步骤都识别到，跳转到第4步
                if (r.bom_header_row && r.cabinet_rows && r.cabinet_rows.length > 0) {
                    this.currentStep = 4;
                }
            } catch (err) {
                ExcelMapperUtils.showError('AI识别失败: ' + err.message);
            } finally {
                this.aiAnalyzing = false;
            }
        },

        autoMatchColumns() {
            ExcelMapperUtils.standardColumns.forEach(stdCol => {
                const synonyms = ExcelMapperUtils.columnSynonyms[stdCol] || [stdCol];
                const match = this.bomColumnsWithIndex.find(bomCol => {
                    const bomColNoSpace = this._normalizeCellText(bomCol.name).replace(/\s+/g, '');
                    for (const syn of synonyms) {
                        const synNoSpace = this._normalizeCellText(syn).replace(/\s+/g, '');
                        if (bomColNoSpace === synNoSpace ||
                            bomColNoSpace.includes(synNoSpace) ||
                            synNoSpace.includes(bomColNoSpace)) {
                            return true;
                        }
                    }
                    return false;
                });
                this.$set(this.columnMapping, stdCol, match ? match.value : '');
            });
        },

        // ==================== 步骤控制 ====================
        nextStep() {
            if (this.currentStep < 4) this.currentStep++;
        },

        prevStep() {
            if (this.currentStep > 1) this.currentStep--;
        },

        goToStep(step) {
            if (step <= this.currentStep) {
                this.currentStep = step;
            }
        },

        skipStep() {
            if (!this._ensureCurrentSheetEditable()) return;

            if (this.currentStep === 1) {
                this.config.category = null;
                this.steps[0].skipped = true;
                this.steps[0].displayValue = '已跳过';
                this.nextStep();
            }
        },

        resetWizard() {
            this.currentStep = 1;
            this.selectedCell = null;
            this.selectedRow = null;
            this.activeCabinetField = null;

            this.config.category = null;
            this.config.cabinet = null;
            this.config.bom_header = null;
            this.config.column_mapping = {};
            this.config.skip_row_keywords = [...this.defaultSkipKeywords];
            this.config.cabinet_start_keywords = [];
            this.config.sheet_name = null;
            this.config.baseline_sheet_name = null;
            // apply_all_sheets 是个人偏好，不在resetWizard中重置

            this.cabinetFields.forEach(f => {
                this.$set(this.cabinetFieldMapping, f, { value: '', row: null, col: null });
            });

            Object.keys(this.columnMapping).forEach(k => this.$delete(this.columnMapping, k));

            this.skipKeywordInput = '';
            this.cabinetStartKeywordInput = '';
            this.step4ClickTarget = 'skip';
            this.result = null;

            this.steps.forEach((step, idx) => {
                step.value = null;
                step.skipped = false;
                step.matchedValue = '';
                step.displayValue = [
                    '点击包含"分类名称"的行',
                    '点击表格选择柜信息行',
                    '点击BOM表头所在的行',
                    '配置过滤关键词'
                ][idx];
            });
        },

        cancelWizard: function() {
            var self = this;
            ExcelMapperUtils.confirm('确定要退出配置向导吗？未保存的配置将丢失。').then(function(result) {
                if (result) {
                    self.showWizard = false;
                    self.resetWizard();
                }
            });
        },

        // ==================== 保存和处理 ====================
        saveAndProcess() {
            if (!this._validateFinalImportConfig()) return;
            if (this._isCurrentSheetEditable()) {
                this._cacheBaselineWizardState();
            }
            // 默认填写清单文件名（去掉扩展名）
            var defaultName = '';
            if (this.currentFile && this.currentFile.name) {
                defaultName = this.currentFile.name.replace(/\.(xlsx|xls)$/i, '');
            }
            this.saveForm.name = defaultName;
            this.saveForm.description = '';
            this.showSaveModal = true;
        },

        truncateText(text, maxLen) {
            if (!text) return '';
            if (text.length <= maxLen) return text;
            return text.substring(0, maxLen) + '...';
        },

        async confirmSave() {
            var name = this.saveForm.name.trim();
            if (!name) {
                ExcelMapperUtils.showError('请输入配置名称');
                return;
            }
            if (name.length > 50) {
                ExcelMapperUtils.showError('配置名称不能超过50个字符');
                return;
            }
            if (this.saveForm.description.length > 100) {
                ExcelMapperUtils.showError('配置描述不能超过100个字符');
                return;
            }

            // 检查是否与已有配置名称重复
            var duplicate = this.configs.find(function(cfg) { return cfg.name === name; });
            if (duplicate) {
                var confirmed = await ExcelMapperUtils.confirm({
                    message: '已存在名为「' + name + '」的配置，是否覆盖？',
                    title: '配置名称重复',
                    confirmButtonText: '覆盖',
                    cancelButtonText: '取消',
                    type: 'warning'
                });
                if (!confirmed) return;
            }

            const baselineSheetName = this.baselineSheetName || this._getBaselineSheetName(this.config);
            const baselineState = (baselineSheetName && this.selectedSheet !== baselineSheetName)
                ? this.sheetWizardStates[baselineSheetName]
                : null;
            const previewDataForSave = baselineState && baselineState.previewData
                ? baselineState.previewData
                : this.previewData;

            const saveConfig = {
                ...this._buildEffectiveConfig(),
                name: this.saveForm.name.trim(),
                description: this.saveForm.description.trim(),
                preview_rows: previewDataForSave ? previewDataForSave.rows : [],
                preview_col_count: previewDataForSave ? previewDataForSave.col_count : 0
            };

            try {
                console.log('saveConfig', saveConfig);
                await ExcelMapperAPI.saveConfig(saveConfig);
                if (window.frmImportAICabinetBom && typeof window.frmImportAICabinetBom.ImportAICabinetBomAndConfig === 'function') {
                    window.frmImportAICabinetBom.ImportAICabinetBomAndConfig(JSON.stringify(saveConfig));
                }
                this.showSaveModal = false;
                await this.exportToImportJson();
                this.loadConfigs();
            } catch (err) {
                ExcelMapperUtils.showError((err && err.message) ? err.message : '保存失败');
            }
        },

        async processOnly() {
            if (!this._validateFinalImportConfig()) return;
            await this.processWithConfig(this._buildEffectiveConfig({ name: '临时配置' }));
        },

        async processWithConfig(submitConfig) {
            if (!await this._guardFileReadable()) return;
            this.result = { type: 'processing', message: '处理中...' };

            try {
                const effectiveConfig = submitConfig || this._buildEffectiveConfig();
                await ExcelMapperAPI.processWithConfig(this.currentFile, effectiveConfig);
                this.result = { type: 'success', message: '处理成功！文件已下载' };
            } catch (err) {
                if (await this._isFileCauseError(err)) {
                    this.result = null;
                    ExcelMapperUtils.showWarning('源文件已变化或被占用，请重新上传文件后再操作。');
                    this.removeFile();
                } else {
                    this.result = { type: 'error', message: '处理失败: ' + err.message };
                }
            }
        },

        async exportToImportJson() {
            if (!this._validateFinalImportConfig()) return;
            if (!await this._guardFileReadable()) return;
            this.result = { type: 'processing', message: '导入数据中...' };

            try {
                const effectiveConfig = this._buildEffectiveConfig();
                const response = await ExcelMapperAPI.exportToImportJson(this.currentFile, effectiveConfig);

                // 直接返回JSON数据，供其他软件使用
                this.result = { type: 'success', message: '导入成功！', jsonData: response.result };
                console.log('导出的JSON数据:', response.result);
                // 这里可以调用其他软件的方法来处理返回的JSON数据

                if (window.frmImportAICabinetBom && typeof window.frmImportAICabinetBom.ImportAICabinetBom === 'function') {
                    window.frmImportAICabinetBom.ImportAICabinetBom(JSON.stringify(response.result));
                }
            } catch (err) {
                if (await this._isFileCauseError(err)) {
                    this.result = null;
                    ExcelMapperUtils.showWarning('源文件已变化或被占用，请重新上传文件后再操作。');
                    this.removeFile();
                } else {
                    this.result = { type: 'error', message: '导入失败: ' + err.message };
                }
            }
        },

        // ==================== 配置管理 ====================
        async loadConfigs() {
            this.configLoading = true;
            try {
                this.configs = await ExcelMapperAPI.getConfigs();
                // 按更新时间倒序排列（回退到创建时间）
                if (this.configs && this.configs.length > 1) {
                    this.configs.sort(function(a, b) {
                        var ta = a.updated_at || a.created_at || '';
                        var tb = b.updated_at || b.created_at || '';
                        return tb < ta ? -1 : tb > ta ? 1 : 0;
                    });
                }
                if ((!this.configs || this.configs.length === 0) && window.frmImportAICabinetBom && typeof window.frmImportAICabinetBom.GetAICabinetBomConfig === 'function') {
                    let str = window.frmImportAICabinetBom.GetAICabinetBomConfig();
                    this.configs = JSON.parse(str);
                }
            } catch (err) {
                console.error('加载配置失败:', err);
                if (window.frmImportAICabinetBom && typeof window.frmImportAICabinetBom.GetAICabinetBomConfig === 'function') {
                    try {
                        let str = window.frmImportAICabinetBom.GetAICabinetBomConfig();
                        this.configs = JSON.parse(str);
                    } catch (e) {
                        console.error('从本地加载配置也失败:', e);
                    }
                }
            } finally {
                this.configLoading = false;
            }
        },

        deleteConfig: function(name) {
            var self = this;
            ExcelMapperUtils.confirm('确定要删除配置"' + name + '"吗？').then(async function(result) {
                if (!result) return;

                try {
                    await ExcelMapperAPI.deleteConfig(name);
                    if (window.frmImportAICabinetBom && typeof window.frmImportAICabinetBom.DeleteAICabinetBomConfig === 'function') {
                        window.frmImportAICabinetBom.DeleteAICabinetBomConfig(name);
                    }
                    self.loadConfigs();
                    if (self.selectedConfig === name) {
                        self.selectedConfig = '';
                    }
                } catch (err) {
                    ExcelMapperUtils.showError('删除失败: ' + err.message);
                }
            });
        },

        async openConfigPreview(cfgName) {
            try {
                // 从OSS加载完整配置（列表里只有摘要，没有column_mappings等详细字段）
                const full = await ExcelMapperAPI.getConfig(cfgName);
                this.previewConfig = full;
                this.showConfigPreview = true;
            } catch (err) {
                ExcelMapperUtils.showError('预览失败: ' + err.message);
            }
        },

        getPreviewRowClass(rowIdx) {
            const classes = [];
            if (this.isPreviewCategoryRow(rowIdx)) classes.push('row-category');
            if (this.isPreviewCabinetRow(rowIdx)) classes.push('row-cabinet');
            if (this.isPreviewBomRow(rowIdx)) classes.push('row-bom');
            return classes.join(' ');
        },

        isPreviewCategoryRow(rowIdx) {
            if (!this.previewConfig) return false;
            return this.previewConfig.category && this.previewConfig.category.row === rowIdx + 1;
        },

        isPreviewCabinetRow(rowIdx) {
            if (!this.previewConfig || !this.previewConfig.cabinet) return false;
            return this.previewConfig.cabinet.rows && this.previewConfig.cabinet.rows.includes(rowIdx + 1);
        },

        isPreviewBomRow(rowIdx) {
            if (!this.previewConfig) return false;
            return this.previewConfig.bom_header && this.previewConfig.bom_header.row === rowIdx + 1;
        },

        // 判断预览配置中的单元格是否是柜信息映射的
        isPreviewCabinetMappedCell(rowIdx, colIdx) {
            if (!this.previewConfig || !this.previewConfig.cabinet) return false;
            const fieldMapping = this.previewConfig.cabinet.fieldMapping;
            if (!fieldMapping) return false;

            for (const field of ['柜号', '型号', '名称', '备注', '尺寸', '数量', '单位', '图号']) {
                const mapping = fieldMapping[field];
                if (mapping && mapping.row === rowIdx + 1 && mapping.col === colIdx + 1) {
                    return true;
                }
            }
            return false;
        },

        // 配置预览中的关键词高亮（模糊匹配）
        isPreviewSkipKeyword(cellValue) {
            if (!cellValue || !this.previewConfig) return false;
            const keywords = this.previewConfig.skip_row_keywords || [];
            const val = String(cellValue).trim();
            if (!val) return false;
            return keywords.some(kw => val.includes(kw));
        },

        isPreviewCabinetEndKeyword(cellValue) {
            if (!cellValue || !this.previewConfig) return false;
            const keywords = this.previewConfig.cabinet_start_keywords || [];
            return keywords.includes(String(cellValue).trim());
        },

        async loadDefaults() {
            try {
                const defaults = await ExcelMapperAPI.getDefaults();
                this.defaultSkipKeywords = defaults.skip_keywords || [];
            } catch (e) {
                console.error('加载默认配置失败:', e);
                this.defaultSkipKeywords = ['小计', '合计', '总计', '费', '税金', '利润'];
            }
        },

        async loadPreferences() {
            try {
                const prefs = await ExcelMapperAPI.getPreferences();
                if (prefs && typeof prefs.apply_all_sheets === 'boolean') {
                    this.config.apply_all_sheets = prefs.apply_all_sheets;
                }
            } catch (e) {
                // 首选项加载失败不影响主流程
            }
        },

        _savePreferencesDebounced: (function() {
            var timer = null;
            return function(prefs) {
                if (timer) clearTimeout(timer);
                timer = setTimeout(function() {
                    ExcelMapperAPI.savePreferences(prefs);
                    timer = null;
                }, 800);
            };
        })(),

        // ==================== 辅助方法 ====================
        setActiveCabinetField(field) {
            if (!this._ensureCurrentSheetEditable()) return;
            this.activeCabinetField = this.activeCabinetField === field ? null : field;
        },

        clearCabinetFieldMapping(field) {
            if (!this._ensureCurrentSheetEditable()) return;
            this.$set(this.cabinetFieldMapping, field, { value: '', row: null, col: null });
            this.updateCabinetConfig();
        },

        isCabinetMappedCell(rowIdx, colIdx) {
            for (const field of this.cabinetFields) {
                const mapping = this.cabinetFieldMapping[field];
                if (mapping && mapping.row === rowIdx + 1 && mapping.col === colIdx + 1) {
                    return true;
                }
            }
            return false;
        },

        addSkipKeyword() {
            if (!this._ensureCurrentSheetEditable()) return;
            const keyword = this.skipKeywordInput.trim();
            if (keyword && !this.config.skip_row_keywords.includes(keyword)) {
                this.config.skip_row_keywords.push(keyword);
                this.steps[3].value = this.config.skip_row_keywords;
                this.steps[3].matchedValue = this.config.skip_row_keywords.join(' | ');
            }
            this.skipKeywordInput = '';
        },

        removeSkipKeyword(idx) {
            if (!this._ensureCurrentSheetEditable()) return;
            this.config.skip_row_keywords.splice(idx, 1);
            if (this.config.skip_row_keywords.length > 0) {
                this.steps[3].value = this.config.skip_row_keywords;
                this.steps[3].matchedValue = this.config.skip_row_keywords.join(' | ');
            } else {
                this.steps[3].value = null;
                this.steps[3].matchedValue = '';
            }
        },

        toggleDefaultSkipKeyword(keyword) {
            if (!this._ensureCurrentSheetEditable()) return;
            this.step4ClickTarget = 'skip';
            const idx = this.config.skip_row_keywords.indexOf(keyword);
            if (idx >= 0) {
                this.config.skip_row_keywords.splice(idx, 1);
            } else {
                this.config.skip_row_keywords.push(keyword);
            }

            if (this.config.skip_row_keywords.length > 0 || this.config.cabinet_start_keywords.length > 0) {
                this.steps[3].value = true;
                this.steps[3].matchedValue = this.config.skip_row_keywords.join(' | ');
            } else {
                this.steps[3].value = null;
                this.steps[3].matchedValue = '';
            }
        },

        addCabinetStartKeyword() {
            if (!this._ensureCurrentSheetEditable()) return;
            const keyword = this.cabinetStartKeywordInput.trim();
            if (keyword && !this.config.cabinet_start_keywords.includes(keyword)) {
                this.config.cabinet_start_keywords.push(keyword);
            }
            this.cabinetStartKeywordInput = '';
        },

        removeCabinetStartKeyword(idx) {
            if (!this._ensureCurrentSheetEditable()) return;
            this.config.cabinet_start_keywords.splice(idx, 1);
        },

        // ==================== 行类型判断 ====================
        isSkipKeyword(cellValue) {
            if (!cellValue) return false;
            const val = String(cellValue).trim();
            if (!val) return false;
            return this.config.skip_row_keywords.some(kw => val.includes(kw));
        },

        isCabinetEndKeyword(cellValue) {
            if (!cellValue) return false;
            return this.config.cabinet_start_keywords.includes(String(cellValue).trim());
        },

        isCategoryRow(rowIdx) {
            return this.config.category && this.config.category.row === rowIdx + 1;
        },

        isCabinetRow(rowIdx) {
            return this.config.cabinet && this.config.cabinet.rows && this.config.cabinet.rows.includes(rowIdx + 1);
        },

        isBomRow(rowIdx) {
            return this.config.bom_header && this.config.bom_header.row === rowIdx + 1;
        },

        getRowClass(rowIdx) {
            return {
                'row-selected': this.selectedRow === rowIdx,
                'row-category': this.isCategoryRow(rowIdx),
                'row-cabinet': this.isCabinetRow(rowIdx),
                'row-bom': this.isBomRow(rowIdx)
            };
        },

        clearCategorySelection() {
            if (!this._ensureCurrentSheetEditable()) return;
            this.config.category = null;
            this.steps[0].value = null;
            this.steps[0].skipped = false;
            this.steps[0].displayValue = '点击包含"分类名称"的行';
            this.steps[0].matchedValue = '';
            this.selectedRow = null;
        },

        clearBomSelection() {
            if (!this._ensureCurrentSheetEditable()) return;
            this.config.bom_header = null;
            this.steps[2].value = null;
            this.steps[2].displayValue = '点击BOM表头所在的行';
            this.steps[2].matchedValue = '';
            Object.keys(this.columnMapping).forEach(k => {
                this.$delete(this.columnMapping, k);
            });
            this.selectedRow = null;
        },

        clearCabinetSelection() {
            if (!this._ensureCurrentSheetEditable()) return;
            this.config.cabinet = null;
            this.steps[1].value = null;
            this.steps[1].displayValue = '点击表格选择柜信息行';
            this.steps[1].matchedValue = '';
            this.activeCabinetField = null;
            this.cabinetFields.forEach(f => {
                this.$set(this.cabinetFieldMapping, f, { value: '', row: null, col: null });
            });
        }
    }
});