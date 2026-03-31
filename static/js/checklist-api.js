/**
 * 检点系统 API 模块
 * 负责所有后端API调用
 */

const ChecklistAPI = {
    baseURL: '/easydata',

    /**
     * 预览Excel文件
     * @param {File} file - Excel文件对象
     * @returns {Promise<Object>} 预览数据
     */
    async previewExcel(file) {
        const formData = new FormData();
        formData.append('file', file);
        
        const resp = await AuthManager.fetch(`${this.baseURL}/api/preview`, {
            method: 'POST',
            body: formData
        });
        
        if (!resp.ok) {
            const err = await resp.json();
            throw new Error(err.detail || '预览失败');
        }
        
        return await resp.json();
    },

    /**
     * 执行检点
     * @param {Object} params - 检点参数
     * @param {File} params.checklistFile - 检点表文件
     * @param {File} params.bomFile - BOM表文件
     * @param {string} params.checklistSheet - 检点表工作表名
     * @param {string} params.bomSheet - BOM表工作表名
     * @param {boolean} params.useLLM - 是否启用LLM
     * @param {string} params.llmApiKey - LLM API Key
     * @returns {Promise<Object>} 检点结果
     */
    async executeChecklist(params) {
        const formData = new FormData();
        formData.append('checklist_file', params.checklistFile);
        formData.append('bom_file', params.bomFile);
        
        if (params.checklistSheet) {
            formData.append('checklist_sheet', params.checklistSheet);
        }
        
        if (params.bomSheet) {
            formData.append('bom_sheet', params.bomSheet);
        }
        
        formData.append('use_llm', params.useLLM || false);
        
        if (params.useLLM && params.llmApiKey) {
            formData.append('llm_api_key', params.llmApiKey);
        }
        
        const resp = await AuthManager.fetch(`${this.baseURL}/api/checklist/execute`, {
            method: 'POST',
            body: formData
        });
        
        if (!resp.ok) {
            const err = await resp.json();
            throw new Error(err.detail || '检点失败');
        }
        
        return await resp.json();
    }
};
