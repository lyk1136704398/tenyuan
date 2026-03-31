/**
 * 检点系统 Vue2 应用主文件
 */

new Vue({
    el: '#app',
    data: {
        // 文件相关
        checklistFile: null,
        bomFile: null,
        checklistDragover: false,
        bomDragover: false,
        
        // Sheet选择
        checklistSheets: [],
        bomSheets: [],
        selectedChecklistSheet: '',
        selectedBomSheet: '',
        
        // 预览数据
        checklistPreview: null,
        bomPreview: null,
        
        // 结果
        checkResult: null,
        loading: false,
        activeTab: 'all',
        
        // LLM配置
        useLLM: false,
        llmApiKey: '',
        
        // 报告Blob
        reportBlob: null
    },
    
    computed: {
        canExecute() {
            return this.checklistFile && this.bomFile;
        },
        
        filteredResults() {
            if (!this.checkResult || !this.checkResult.results) return [];
            const results = this.checkResult.results;
            if (this.activeTab === 'all') return results;
            return results.filter(r => r.status === this.activeTab);
        }
    },
    
    methods: {
        // 文件选择处理
        handleChecklistSelect(e) {
            const file = e.target.files[0];
            if (file && ChecklistUtils.validateFileType(file, ['.xlsx', '.xls'])) {
                this.checklistFile = file;
                this.previewFile(file, 'checklist');
            }
        },
        
        handleBomSelect(e) {
            const file = e.target.files[0];
            if (file && ChecklistUtils.validateFileType(file, ['.xlsx', '.xls'])) {
                this.bomFile = file;
                this.previewFile(file, 'bom');
            }
        },
        
        // 拖拽处理
        handleChecklistDrop(e) {
            this.checklistDragover = false;
            const file = e.dataTransfer.files[0];
            if (file && ChecklistUtils.validateFileType(file, ['.xlsx', '.xls'])) {
                this.checklistFile = file;
                this.previewFile(file, 'checklist');
            }
        },
        
        handleBomDrop(e) {
            this.bomDragover = false;
            const file = e.dataTransfer.files[0];
            if (file && ChecklistUtils.validateFileType(file, ['.xlsx', '.xls'])) {
                this.bomFile = file;
                this.previewFile(file, 'bom');
            }
        },
        
        // 移除文件
        removeChecklist() {
            this.checklistFile = null;
            this.checklistPreview = null;
            this.checklistSheets = [];
            this.selectedChecklistSheet = '';
        },
        
        removeBom() {
            this.bomFile = null;
            this.bomPreview = null;
            this.bomSheets = [];
            this.selectedBomSheet = '';
        },
        
        // 预览文件
        async previewFile(file, type) {
            try {
                const data = await ChecklistAPI.previewExcel(file);
                
                if (type === 'checklist') {
                    this.checklistPreview = data;
                    this.checklistSheets = data.sheets || [];
                    this.selectedChecklistSheet = data.current_sheet || '';
                } else {
                    this.bomPreview = data;
                    this.bomSheets = data.sheets || [];
                    this.selectedBomSheet = data.current_sheet || '';
                }
            } catch (e) {
                console.error('预览失败:', e);
                ChecklistUtils.showError('预览失败: ' + e.message);
            }
        },
        
        // 执行检点
        async executeChecklist() {
            if (!this.canExecute) return;
            
            this.loading = true;
            this.checkResult = null;
            this.reportBlob = null;
            
            try {
                const data = await ChecklistAPI.executeChecklist({
                    checklistFile: this.checklistFile,
                    bomFile: this.bomFile,
                    checklistSheet: this.selectedChecklistSheet,
                    bomSheet: this.selectedBomSheet,
                    useLLM: this.useLLM,
                    llmApiKey: this.llmApiKey
                });
                
                this.checkResult = data.summary;
                
                // 保存报告Blob
                if (data.report_base64) {
                    this.reportBlob = ChecklistUtils.base64ToBlob(
                        data.report_base64,
                        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                    );
                }
                
            } catch (e) {
                ChecklistUtils.showError('检点失败: ' + e.message);
            } finally {
                this.loading = false;
            }
        },
        
        // 下载报告
        downloadReport() {
            if (!this.reportBlob) {
                ChecklistUtils.showError('报告未生成');
                return;
            }
            
            const filename = `检点报告_${ChecklistUtils.formatDate(new Date())}.xlsx`;
            ChecklistUtils.downloadBlob(this.reportBlob, filename);
        },
        
        // 获取状态文本
        getStatusText(status) {
            return ChecklistUtils.getStatusText(status);
        },
        
        // 获取规则内容
        getRuleContent(ruleId) {
            if (!this.checkResult || !this.checkResult.rules) return '';
            const rule = this.checkResult.rules.find(r => r.id === ruleId);
            return rule ? rule.content : '';
        },
        
        // 触发文件选择
        triggerChecklistUpload() {
            this.$refs.checklistInput.click();
        },
        
        triggerBomUpload() {
            this.$refs.bomInput.click();
        }
    }
});
