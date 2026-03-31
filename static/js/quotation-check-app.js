/**
 * 报价BOM校验系统 - Vue应用
 */
new Vue({
    el: '#app',
    data: {
        // 文件上传
        file: null,
        isDragover: false,
        
        // 状态
        stage: 'upload',   // upload -> preview -> validating -> result
        loading: false,
        error: '',
        progressText: '',
        
        // 预览数据
        previewData: null,
        
        // 选项
        useApi: true,
        selectedSheets: [],
        
        // 结果数据
        summary: null,
        reportBase64: '',
        
        // 结果筛选
        resultTab: 'all',  // all / fail / warn / pass / skip
        expandedCabinets: {},
        
        // 规则列表
        rules: [],

        // ===== 规则管理 =====
        showRuleManager: false,
        ruleManagerLoading: false,
        ruleError: '',
        ruleSuccess: '',

        // 新增规则
        showAddForm: false,
        newRuleDesc: '',
        useLlm: false,
        parseLoading: false,
        parsedRule: null,
        parseError: '',

        // 编辑规则
        editingRuleId: null,
        editForm: {
            name: '',
            description: '',
            enabled: true,
            severity: 'error',
        },

        // 删除确认
        deleteConfirmId: null,

        // 规则类型名称映射
        ruleTypeLabels: {
            quantity_ratio: '数量比例',
            accessory_check: '附件检查',
            conditional_accessory: '条件附件',
            spec_comparison: '规格比较',
            existence_check: '存在性检查',
            param_comparison: '参数阈值',
            cross_item_param: '跨元件参数',
            ai_inference: 'AI推理',
            ai_review: 'AI审查',
            brand_price_check: '品牌价格',
        },
        
        // 层级信息
        layerLabels: {
            1: 'L1 基础规则',
            2: 'L2 工程规则',
            3: 'L3 经验规则',
        },
        layerColors: {
            1: '#52c41a',
            2: '#1890ff',
            3: '#722ed1',
        },
        categoryLabels: {
            'HV': '高压柜',
            'LV': '低压柜',
        },
        
        // 规则管理筛选
        ruleFilterCategory: 'all',  // all / HV / LV
        ruleFilterLayer: 'all',     // all / 1 / 2 / 3
        
        // 层级统计
        layerSummary: {},
        
        // 结果层级筛选
        resultLayerTab: 'all',  // all / 1 / 2 / 3

        // ===== 自定义工程规则（品牌价格） =====
        showBrandPriceInput: false,
        bpInputMode: 'text',       // text / excel
        bpText: '',
        bpFile: null,
        bpParseLoading: false,
        bpError: '',
        brandPriceSpec: null,      // 解析后的品牌价格规格
        bpUseLlm: false,           // 是否使用LLM大模型识别
        bpParseMode: '',           // 最近一次解析模式 'regex' / 'llm'
        bpEditingIdx: -1,          // 正在编辑的规则索引, -1表示不在编辑
        llmRawResponse: '',        // LLM原始返回（调试用）
        llmSummary: '',            // LLM规则摘要
        showLlmDebug: false,       // 是否展开LLM调试信息

        // ===== 校验层级和规则选择 =====
        selectedLayers: [1, 2, 3],  // 选中的校验层级（默认全选）
        layerSelectAll: true,          // 是否全选层级
        showRuleSelect: false,         // 是否显示规则选择面板
        selectedRuleIds: [],           // 选中的具体规则ID列表（空=全部）
        ruleSelectMode: 'layer',       // 校验模式: 'layer'=按层级 / 'rule'=按规则
        useLlmBrandMatch: false,       // 是否启用LLM智能品牌匹配
        expandedBomRows: {},           // BOM行内联展开状态
    },
    
    computed: {
        filteredResults() {
            if (!this.summary || !this.summary.results) return [];
            var results = this.summary.results;
            
            // 按状态筛选
            if (this.resultTab !== 'all') {
                results = results.filter(function(r) { return r.status === this.resultTab; }.bind(this));
            }
            
            // 按层级筛选
            if (this.resultLayerTab !== 'all') {
                var layerNum = parseInt(this.resultLayerTab);
                results = results.filter(function(r) { 
                    return r.details && r.details.layer === layerNum; 
                });
            }
            
            return results;
        },
        
        cabinets() {
            return this.summary ? (this.summary.cabinets || []) : [];
        },
        
        failCount() {
            return this.summary ? this.summary.failed : 0;
        },
        warnCount() {
            return this.summary ? this.summary.warned : 0;
        },
        passCount() {
            return this.summary ? this.summary.passed : 0;
        },
        skipCount() {
            return this.summary ? this.summary.skipped : 0;
        },

        enabledRuleCount() {
            return this.rules.filter(function(r) { return r.enabled; }).length;
        },
        
        /** 规则管理面板中的筛选后规则列表 */
        filteredRules() {
            var self = this;
            return this.rules.filter(function(r) {
                if (self.ruleFilterCategory !== 'all' && r.category !== self.ruleFilterCategory) return false;
                if (self.ruleFilterLayer !== 'all' && r.layer !== parseInt(self.ruleFilterLayer)) return false;
                return true;
            });
        },
        
        /** 结果按层级分组统计 */
        resultLayerStats() {
            return this.summary ? (this.summary.layer_stats || {}) : {};
        },
    },
    
    methods: {
        // === 文件处理 ===
        handleDrop(e) {
            this.isDragover = false;
            const files = e.dataTransfer.files;
            if (files.length > 0) this.selectFile(files[0]);
        },
        
        handleFileSelect(e) {
            if (e.target.files.length > 0) {
                this.selectFile(e.target.files[0]);
            }
        },
        
        selectFile(file) {
            if (!file.name.match(/\.(xlsx|xls)$/i)) {
                this.error = '请上传 .xlsx 或 .xls 格式的文件';
                return;
            }
            this.file = file;
            this.error = '';
            this.stage = 'upload';
            this.summary = null;
            this.previewData = null;
            this.parsePreview();
        },
        
        removeFile() {
            this.file = null;
            this.stage = 'upload';
            this.summary = null;
            this.previewData = null;
            this.error = '';
            if (this.$refs.fileInput) this.$refs.fileInput.value = '';
        },
        
        // === 解析预览 ===
        async parsePreview() {
            if (!this.file) return;
            this.loading = true;
            this.error = '';
            try {
                const data = await QuotationCheckAPI.parsePreview(this.file);
                this.previewData = data;
                this.selectedSheets = data.sheets || [];
                this.stage = 'preview';
            } catch (e) {
                this.error = e.message || '解析失败';
            } finally {
                this.loading = false;
            }
        },
        
        // === 执行校验 ===
        async startValidation() {
            if (!this.file) return;
            this.stage = 'validating';
            this.loading = true;
            this.error = '';
            this.progressText = '正在解析报价文件并调用元件API...';
            
            try {
                var sheetsParam = this.selectedSheets.length > 0
                    ? this.selectedSheets.join(',')
                    : null;
                
                // 构建层级/规则筛选参数
                var layersParam = null;
                var ruleIdsParam = null;
                if (this.ruleSelectMode === 'layer' && !this.layerSelectAll) {
                    layersParam = this.selectedLayers;
                } else if (this.ruleSelectMode === 'rule' && this.selectedRuleIds.length > 0) {
                    ruleIdsParam = this.selectedRuleIds;
                }
                
                var data = await QuotationCheckAPI.validate(
                    this.file,
                    sheetsParam,
                    this.useApi,
                    this.brandPriceSpec,
                    layersParam,
                    ruleIdsParam,
                    this.useLlmBrandMatch
                );
                
                this.summary = data.summary;
                this.reportBase64 = data.report_base64;
                this.stage = 'result';
                this.resultTab = this.summary.failed > 0 ? 'fail' : 'all';
            } catch (e) {
                this.error = e.message || '校验失败';
                this.stage = 'preview';
            } finally {
                this.loading = false;
                this.progressText = '';
            }
        },
        
        // === 下载报告 ===
        downloadReport() {
            if (!this.reportBase64) return;
            var filename = '报价校验报告_' + (this.file ? this.file.name.replace(/\.\w+$/, '') : '') + '.xlsx';
            QuotationCheckAPI.downloadReport(this.reportBase64, filename);
        },
        
        // === 结果展示 ===
        toggleCabinet(cabId) {
            this.$set(this.expandedCabinets, cabId, !this.expandedCabinets[cabId]);
        },
        
        getCabinetResults(cabId) {
            if (!this.summary) return [];
            return this.summary.results.filter(function(r) { return r.cabinet_id === cabId; });
        },
        
        getCabinetItems(cabId) {
            var cab = this.cabinets.find(function(c) { return c.cabinet_id === cabId; });
            return cab ? (cab.items || []) : [];
        },

        normalizeItemName(name) {
            return String(name || '')
                .replace(/\u3000/g, ' ')
                .replace(/\s+/g, ' ')
                .trim();
        },
        
        // 获取指定元件的所有校验结果（item_name直接关联 或 affected_item_names关联）
        getItemResults(cabId, itemName) {
            var normName = this.normalizeItemName(itemName);
            if (!normName) return [];

            return this.getCabinetResults(cabId).filter(function(r) {
                var normalize = function(name) {
                    return String(name || '')
                        .replace(/\u3000/g, ' ')
                        .replace(/\s+/g, ' ')
                        .trim();
                };

                // 1) 显式 item_name 关联（品牌价格、自定义规则等）
                var rName = normalize(r.item_name);
                if (rName && rName === normName) return true;

                // 2) 标准规则：affected_item_names 数组关联
                if (r.details && r.details.affected_item_names && r.details.affected_item_names.length) {
                    for (var i = 0; i < r.details.affected_item_names.length; i++) {
                        if (normalize(r.details.affected_item_names[i]) === normName) return true;
                    }
                }

                // 3) 兼容部分自定义规则写在 details.item_name
                if (r.details && normalize(r.details.item_name) === normName) return true;

                // 4) 自定义规则兜底：消息中包含元件名时也认为该结果关联本BOM行
                // 仅对 BP-* 规则生效，避免误关联普通规则
                var ruleId = String(r.rule_id || '');
                if (ruleId.indexOf('BP-') === 0) {
                    var msg = String(r.message || '');
                    if (msg.indexOf(normName) >= 0) return true;
                }

                return false;
            });
        },
        
        // 获取柜级别的校验结果（无元件关联）
        getCabinetLevelResults(cabId) {
            var self = this;
            return this.getCabinetResults(cabId).filter(function(r) {
                if (r.item_name) return false;
                if (r.details && r.details.affected_item_names && r.details.affected_item_names.length > 0) return false;
                return true;
            });
        },
        
        // 获取BOM行的最严重状态
        getBomItemWorstStatus(cabId, itemName) {
            var results = this.getItemResults(cabId, itemName);
            if (!results.length) return 'none';
            if (results.some(function(r) { return r.status === 'fail'; })) return 'fail';
            if (results.some(function(r) { return r.status === 'warn'; })) return 'warn';
            if (results.some(function(r) { return r.status === 'pass'; })) return 'pass';
            return 'skip';
        },
        
        // 切换BOM行内联展开
        toggleBomRow(key) {
            this.$set(this.expandedBomRows, key, !this.expandedBomRows[key]);
        },
        
        // 获取BOM行样式类
        getBomRowClass(cabId, itemName) {
            var status = this.getBomItemWorstStatus(cabId, itemName);
            if (status === 'fail') return 'bom-row-fail';
            if (status === 'warn') return 'bom-row-warn';
            if (status === 'pass') return 'bom-row-pass';
            return '';
        },
        
        // 状态图标
        worstStatusIcon(status) {
            var icons = { pass: '✓', fail: '✗', warn: '⚠', skip: '·', none: '' };
            return icons[status] || '';
        },
        
        getCabinetPassRate(cabId) {
            var results = this.getCabinetResults(cabId);
            var active = results.filter(function(r) { return r.status !== 'skip'; });
            if (active.length === 0) return 'N/A';
            var passed = active.filter(function(r) { return r.status === 'pass'; }).length;
            return Math.round(passed / active.length * 100) + '%';
        },
        
        statusLabel(status) {
            var map = { pass: '✓ 通过', fail: '✗ 失败', warn: '⚠ 警告', skip: '· 跳过', info: 'ℹ 提示' };
            return map[status] || status;
        },
        
        statusClass(status) {
            return 'status-' + status;
        },
        
        // === 重新校验 ===
        resetToUpload() {
            this.stage = 'upload';
            this.summary = null;
            this.previewData = null;
            this.reportBase64 = '';
        },
        
        // 复位并重新开始
        restart() {
            this.file = null;
            this.stage = 'upload';
            this.summary = null;
            this.previewData = null;
            this.reportBase64 = '';
            this.error = '';
            this.loading = false;
            this.brandPriceSpec = null;
            this.bpText = '';
            this.bpFile = null;
            this.bpError = '';
            this.bpUseLlm = false;
            this.bpParseMode = '';
            this.bpEditingIdx = -1;
            this.llmRawResponse = '';
            this.llmSummary = '';
            this.showLlmDebug = false;
            this.showBrandPriceInput = false;
            this.selectedLayers = [1, 2, 3];
            this.layerSelectAll = true;
            this.selectedRuleIds = [];
            this.ruleSelectMode = 'layer';
            this.showRuleSelect = false;
            this.useLlmBrandMatch = false;
            if (this.$refs.fileInput) this.$refs.fileInput.value = '';
        },

        // ============================================================
        // ==================== 品牌价格规格 ==========================
        // ============================================================
        
        /** 解析品牌价格规格文本 */
        async parseBrandPriceText() {
            if (!this.bpText.trim()) {
                this.bpError = '请输入品牌价格规格文本';
                return;
            }
            this.bpParseLoading = true;
            this.bpError = '';
            try {
                var data = await QuotationCheckAPI.parseBrandPriceText(this.bpText.trim(), this.bpUseLlm);
                // 保存LLM调试信息
                this.llmRawResponse = data.llm_raw_response || '';
                this.llmSummary = data.llm_summary || '';
                if (data.status === 'ok' && data.spec) {
                    this.brandPriceSpec = data.spec;
                    this.bpParseMode = data.parse_mode || (this.bpUseLlm ? 'llm' : 'regex');
                    if (!data.spec.rules || data.spec.rules.length === 0) {
                        this.bpError = '未能解析出有效的品牌价格规则，请检查输入格式';
                        this.brandPriceSpec = null;
                    }
                } else {
                    this.bpError = '解析失败，请检查输入格式';
                }
            } catch (e) {
                this.bpError = e.message || '解析请求失败';
            } finally {
                this.bpParseLoading = false;
            }
        },
        
        /** 处理品牌价格Excel文件选择 */
        handleBpFileSelect(e) {
            if (e.target.files.length > 0) {
                var file = e.target.files[0];
                if (!file.name.match(/\.(xlsx|xls)$/i)) {
                    this.bpError = '请上传 .xlsx 或 .xls 格式的文件';
                    return;
                }
                this.bpFile = file;
                this.bpError = '';
            }
        },
        
        /** 解析品牌价格Excel */
        async parseBrandPriceExcel() {
            if (!this.bpFile) return;
            this.bpParseLoading = true;
            this.bpError = '';
            try {
                var data = await QuotationCheckAPI.parseBrandPriceExcel(this.bpFile, this.bpUseLlm);
                // 保存LLM调试信息
                this.llmRawResponse = data.llm_raw_response || '';
                this.llmSummary = data.llm_summary || '';
                var spec = null;
                if (data) {
                    if (data.spec) {
                        spec = data.spec;
                    } else if (data.result) {
                        spec = data.result;
                    } else if (data.data) {
                        spec = data.data;
                    } else if (data.rules) {
                        spec = data;
                    }
                }

                if (typeof spec === 'string') {
                    try {
                        spec = JSON.parse(spec);
                    } catch (e) {
                        spec = null;
                    }
                }

                if (spec && !Array.isArray(spec.rules)) {
                    spec.rules = [];
                }

                if ((data.status === 'ok' || !data.status) && spec) {
                    this.brandPriceSpec = spec;
                    this.bpParseMode = data.parse_mode || (this.bpUseLlm ? 'llm' : 'regex');
                    if (!spec.rules || spec.rules.length === 0) {
                        this.bpError = '未能从Excel中解析出有效的品牌价格规则';
                        this.brandPriceSpec = null;
                    }
                } else {
                    this.bpError = (data && data.detail) ? data.detail : '解析失败：接口返回中未找到规则数据';
                }
            } catch (e) {
                this.bpError = e.message || '解析请求失败';
            } finally {
                this.bpParseLoading = false;
            }
        },
        
        /** 清除品牌价格规格 */
        clearBrandPriceSpec() {
            this.brandPriceSpec = null;
            this.bpText = '';
            this.bpFile = null;
            this.bpError = '';
            this.bpParseMode = '';
            this.bpEditingIdx = -1;
            this.llmRawResponse = '';
            this.llmSummary = '';
            this.showLlmDebug = false;
        },

        /** 开始编辑品牌价格规则 */
        startBpRuleEdit(idx) {
            this.bpEditingIdx = idx;
        },

        /** 保存品牌价格规则编辑 */
        saveBpRuleEdit(idx) {
            this.bpEditingIdx = -1;
            // 数据已通过v-model直接绑定到brandPriceSpec.rules[idx]
        },

        /** 取消品牌价格规则编辑 */
        cancelBpRuleEdit() {
            this.bpEditingIdx = -1;
        },

        /** 删除品牌价格规则 */
        removeBpRule(idx) {
            if (this.brandPriceSpec && this.brandPriceSpec.rules) {
                this.brandPriceSpec.rules.splice(idx, 1);
                if (this.brandPriceSpec.rules.length === 0) {
                    this.brandPriceSpec = null;
                }
            }
        },

        /** 添加空品牌价格规则 */
        addBpRule() {
            if (!this.brandPriceSpec) {
                this.brandPriceSpec = { main_brand: '', cabinet_type: '', rules: [], raw_text: '' };
            }
            this.brandPriceSpec.rules.push({
                component_category: '',
                brand: '',
                price_mode: 'none',
                price_multiplier: 0,
                price_fixed: 0,
                series: '',
                brand_note: '',
                special_note: '',
                match_keywords: [],
                raw_text: '',
                rule_type: 'brand_price',
                model_spec: '',
                scope_action: '',
                selection_basis: '',
                parameter_requirements: {},
            });
            this.bpEditingIdx = this.brandPriceSpec.rules.length - 1;
        },
        
        /** 规则类型显示标签 */
        ruleTypeDisplayLabel(ruleType) {
            var labels = {
                'brand_price': '品牌价格',
                'model_spec': '型号规格',
                'scope': '报价范围',
                'selection': '选型方式',
                'general': '其他'
            };
            return labels[ruleType] || '品牌价格';
        },

        // ============================================================
        // ================== 校验层级/规则选择 ========================
        // ============================================================
        
        /** 切换校验层级选中状态 */
        toggleLayer(layer) {
            var idx = this.selectedLayers.indexOf(layer);
            if (idx >= 0) {
                this.selectedLayers.splice(idx, 1);
            } else {
                this.selectedLayers.push(layer);
            }
            this.layerSelectAll = this.selectedLayers.length >= 3;
        },

        /** 切换全选层级 */
        toggleAllLayers() {
            if (this.layerSelectAll) {
                this.selectedLayers = [];
                this.layerSelectAll = false;
            } else {
                this.selectedLayers = [1, 2, 3];
                this.layerSelectAll = true;
            }
        },

        /** 切换校验模式 */
        setRuleSelectMode(mode) {
            this.ruleSelectMode = mode;
            if (mode === 'layer') {
                this.selectedRuleIds = [];
            } else {
                this.selectedLayers = [1, 2, 3];
                this.layerSelectAll = true;
            }
        },

        /** 切换单个规则选中状态 */
        toggleRuleId(ruleId) {
            var idx = this.selectedRuleIds.indexOf(ruleId);
            if (idx >= 0) {
                this.selectedRuleIds.splice(idx, 1);
            } else {
                this.selectedRuleIds.push(ruleId);
            }
        },

        /** 选中某层全部规则 */
        selectLayerRules(layer) {
            var self = this;
            var layerRules = this.rules.filter(function(r) { return r.layer === layer && r.enabled; });
            layerRules.forEach(function(r) {
                if (self.selectedRuleIds.indexOf(r.id) < 0) {
                    self.selectedRuleIds.push(r.id);
                }
            });
        },

        /** 清空规则选择 */
        clearRuleSelection() {
            this.selectedRuleIds = [];
        },

        /** 只校验某一条规则 */
        runSingleRule(ruleId) {
            this.ruleSelectMode = 'rule';
            this.selectedRuleIds = [ruleId];
            if (this.file && this.stage === 'preview') {
                this.startValidation();
            }
        },

        // ============================================================
        // ==================== 规则管理 ==============================
        // ============================================================
        
        /** 打开规则管理面板 */
        async openRuleManager() {
            this.showRuleManager = true;
            this.ruleError = '';
            this.ruleSuccess = '';
            this.resetAddForm();
            this.editingRuleId = null;
            this.deleteConfirmId = null;
            await this.loadRules();
        },

        /** 关闭规则管理面板 */
        closeRuleManager() {
            this.showRuleManager = false;
            this.resetAddForm();
            this.editingRuleId = null;
            this.deleteConfirmId = null;
        },

        /** 加载规则列表 */
        async loadRules() {
            this.ruleManagerLoading = true;
            try {
                var data = await QuotationCheckAPI.getRules();
                this.rules = data.rules ? data.rules.rules : [];
                this.layerSummary = data.layer_summary || {};
            } catch (e) {
                this.ruleError = '加载规则列表失败: ' + (e.message || '');
            } finally {
                this.ruleManagerLoading = false;
            }
        },

        /** 切换规则启用/禁用 */
        async toggleRuleEnabled(rule) {
            var newVal = !rule.enabled;
            try {
                await QuotationCheckAPI.toggleRule(rule.id, newVal);
                rule.enabled = newVal;
                this.showRuleSuccess(newVal ? '已启用: ' + rule.name : '已禁用: ' + rule.name);
            } catch (e) {
                this.ruleError = e.message || '操作失败';
            }
        },

        /** 显示成功提示(自动消失) */
        showRuleSuccess(msg) {
            this.ruleSuccess = msg;
            this.ruleError = '';
            var self = this;
            setTimeout(function() { self.ruleSuccess = ''; }, 2500);
        },

        // --- 新增规则 ---

        /** 显示新增表单 */
        openAddForm() {
            this.showAddForm = true;
            // 清空表单字段但保持showAddForm为true
            this.newRuleDesc = '';
            this.parsedRule = null;
            this.parseError = '';
            this.parseLoading = false;
            this.useLlm = false;
        },

        /** 重置新增表单 */
        resetAddForm() {
            this.showAddForm = false;
            this.newRuleDesc = '';
            this.parsedRule = null;
            this.parseError = '';
            this.parseLoading = false;
            this.useLlm = false;
        },

        /** 智能解析自然语言描述 */
        async parseDescription() {
            if (!this.newRuleDesc.trim()) {
                this.parseError = '请输入规则描述';
                return;
            }
            this.parseLoading = true;
            this.parseError = '';
            this.parsedRule = null;
            try {
                var data = await QuotationCheckAPI.parseRuleDescription(this.newRuleDesc.trim(), this.useLlm);
                if (data.status === 'ok' && data.parsed_rule && !data.parsed_rule.error) {
                    this.parsedRule = data.parsed_rule;
                } else {
                    this.parseError = (data.parsed_rule && data.parsed_rule.error) || '解析失败，请尝试更明确的描述';
                }
            } catch (e) {
                this.parseError = e.message || '解析请求失败';
            } finally {
                this.parseLoading = false;
            }
        },

        /** 确认添加解析出的规则 */
        async confirmAddRule() {
            if (!this.parsedRule) return;
            try {
                await QuotationCheckAPI.addRule(this.parsedRule);
                this.showRuleSuccess('规则添加成功: ' + this.parsedRule.name);
                this.resetAddForm();
                await this.loadRules();
            } catch (e) {
                this.ruleError = e.message || '添加失败';
            }
        },

        // --- 编辑规则 ---

        /** 开始编辑 */
        startEdit(rule) {
            this.editingRuleId = rule.id;
            this.editForm = {
                name: rule.name,
                description: rule.description,
                enabled: rule.enabled,
                severity: rule.severity || 'error',
            };
        },

        /** 取消编辑 */
        cancelEdit() {
            this.editingRuleId = null;
        },

        /** 保存编辑 */
        async saveEdit(rule) {
            try {
                var updated = JSON.parse(JSON.stringify(rule));
                updated.name = this.editForm.name;
                updated.description = this.editForm.description;
                updated.enabled = this.editForm.enabled;
                updated.severity = this.editForm.severity;
                await QuotationCheckAPI.updateRule(rule.id, updated);
                this.showRuleSuccess('规则已更新: ' + updated.name);
                this.editingRuleId = null;
                await this.loadRules();
            } catch (e) {
                this.ruleError = e.message || '更新失败';
            }
        },

        // --- 删除规则 ---

        /** 请求确认删除 */
        requestDelete(ruleId) {
            this.deleteConfirmId = ruleId;
        },

        /** 取消删除 */
        cancelDelete() {
            this.deleteConfirmId = null;
        },

        /** 确认删除 */
        async confirmDelete(ruleId) {
            try {
                await QuotationCheckAPI.deleteRule(ruleId);
                this.showRuleSuccess('规则已删除');
                this.deleteConfirmId = null;
                await this.loadRules();
            } catch (e) {
                this.ruleError = e.message || '删除失败';
            }
        },

        /** 获取规则类型标签 */
        ruleTypeLabel(type) {
            return this.ruleTypeLabels[type] || type;
        },
        
        /** 获取层级标签 */
        layerLabel(layer) {
            return this.layerLabels[layer] || ('L' + layer);
        },
        
        /** 获取层级颜色 */
        layerColor(layer) {
            return this.layerColors[layer] || '#666';
        },
        
        /** 获取分类标签 */
        categoryLabel(cat) {
            return this.categoryLabels[cat] || cat;
        },

        /** 格式化规则的简要配置信息 */
        ruleConfigSummary(rule) {
            if (!rule.type) return '';
            if (rule.type === 'quantity_ratio') {
                return '比例 1:' + (rule.ratio || '?');
            }
            if (rule.type === 'accessory_check') {
                var parts = [];
                if (rule.required_accessories) {
                    rule.required_accessories.forEach(function(acc) {
                        parts.push(acc.name + '×' + (acc.quantity || acc.min_quantity || 1));
                    });
                }
                return parts.join(', ') || '附件检查';
            }
            if (rule.type === 'conditional_accessory') {
                return '条件附件';
            }
            if (rule.type === 'spec_comparison' || rule.type === 'cross_item_param') {
                var desc = rule.comparison_description || rule.comparison || '≥';
                return desc.length > 30 ? desc.substring(0, 30) + '...' : desc;
            }
            if (rule.type === 'param_comparison') {
                return (rule.check_description || '').substring(0, 30) + (rule.check_description && rule.check_description.length > 30 ? '...' : '');
            }
            if (rule.type === 'existence_check') {
                return rule.check_description || '存在性检查';
            }
            if (rule.type === 'ai_inference' || rule.type === 'ai_review') {
                return '🤖 AI分析';
            }
            return '';
        },
        
        /** 获取结果的层级标记 */
        getResultLayer(result) {
            if (result.details && result.details.layer) {
                return result.details.layer;
            }
            return 0;
        },
        
        /** 获取结果的分类标记 */
        getResultCategory(result) {
            if (result.details && result.details.category) {
                return result.details.category;
            }
            return '';
        },
    },
    
    mounted() {
        // 预加载规则列表
        var self = this;
        QuotationCheckAPI.getRules().then(function(data) {
            self.rules = data.rules ? data.rules.rules : [];
            self.layerSummary = data.layer_summary || {};
        }).catch(function() {});
    }
});
