/**
 * 报价BOM校验系统 - API调用模块
 */
const QuotationCheckAPI = {
    /**
     * 获取鉴权headers
     */
    getAuthHeaders() {
        const token = localStorage.getItem('access_token') || '';
        return token ? { 'Authorization': 'Bearer ' + token } : {};
    },

    /**
     * 预览报价文件（解析柜子列表）
     */
    async parsePreview(file) {
        const formData = new FormData();
        formData.append('file', file);
        
        const resp = await fetch('api/quotation/parse-preview', {
            method: 'POST',
            body: formData,
            headers: this.getAuthHeaders()
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || `请求失败: ${resp.status}`);
        }
        return resp.json();
    },

    /**
     * 执行报价BOM校验
     */
    async validate(file, sheetNames, useApi, brandPriceSpec, selectedLayers, selectedRuleIds, useLlmBrandMatch) {
        const formData = new FormData();
        formData.append('file', file);
        if (sheetNames) {
            formData.append('sheet_names', sheetNames);
        }
        formData.append('use_api', useApi ? 'true' : 'false');
        if (brandPriceSpec) {
            formData.append('brand_price_spec_json', JSON.stringify(brandPriceSpec));
        }
        if (selectedLayers && selectedLayers.length > 0) {
            formData.append('selected_layers', selectedLayers.join(','));
        }
        if (selectedRuleIds && selectedRuleIds.length > 0) {
            formData.append('selected_rule_ids', selectedRuleIds.join(','));
        }
        if (useLlmBrandMatch) {
            formData.append('use_llm_brand_match', 'true');
        }
        
        const resp = await fetch('api/quotation/validate', {
            method: 'POST',
            body: formData,
            headers: this.getAuthHeaders()
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || `校验失败: ${resp.status}`);
        }
        return resp.json();
    },

    /**
     * 获取校验规则列表
     */
    async getRules() {
        const resp = await fetch('api/quotation/rules', {
            headers: this.getAuthHeaders()
        });
        if (!resp.ok) {
            throw new Error('获取规则失败');
        }
        return resp.json();
    },

    /**
     * 下载base64报告
     */
    downloadReport(base64Data, filename) {
        const byteChars = atob(base64Data);
        const byteNums = new Array(byteChars.length);
        for (let i = 0; i < byteChars.length; i++) {
            byteNums[i] = byteChars.charCodeAt(i);
        }
        const byteArray = new Uint8Array(byteNums);
        const blob = new Blob([byteArray], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename || '报价校验报告.xlsx';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    },

    // ==================== 规则管理 ====================

    /**
     * 添加新规则
     */
    async addRule(rule) {
        const resp = await fetch('api/quotation/rules', {
            method: 'POST',
            headers: { ...this.getAuthHeaders(), 'Content-Type': 'application/json' },
            body: JSON.stringify({ rule })
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '添加规则失败');
        }
        return resp.json();
    },

    /**
     * 更新规则
     */
    async updateRule(ruleId, rule) {
        const resp = await fetch('api/quotation/rules/' + ruleId, {
            method: 'PUT',
            headers: { ...this.getAuthHeaders(), 'Content-Type': 'application/json' },
            body: JSON.stringify({ rule })
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '更新规则失败');
        }
        return resp.json();
    },

    /**
     * 删除规则
     */
    async deleteRule(ruleId) {
        const resp = await fetch('api/quotation/rules/' + ruleId, {
            method: 'DELETE',
            headers: this.getAuthHeaders()
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '删除规则失败');
        }
        return resp.json();
    },

    /**
     * 切换规则启用/禁用
     */
    async toggleRule(ruleId, enabled) {
        const resp = await fetch('api/quotation/rules/' + ruleId + '/toggle', {
            method: 'PUT',
            headers: { ...this.getAuthHeaders(), 'Content-Type': 'application/json' },
            body: JSON.stringify({ enabled })
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '切换规则失败');
        }
        return resp.json();
    },

    /**
     * 解析自然语言规则描述
     */
    async parseRuleDescription(description, useLlm) {
        const resp = await fetch('api/quotation/rules/parse', {
            method: 'POST',
            headers: { ...this.getAuthHeaders(), 'Content-Type': 'application/json' },
            body: JSON.stringify({ description, use_llm: useLlm || false })
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '解析失败');
        }
        return resp.json();
    },

    // ==================== 品牌价格规格 ====================

    /**
     * 解析品牌价格规格文本（支持LLM语义识别）
     */
    async parseBrandPriceText(text, useLlm) {
        const resp = await fetch('api/quotation/brand-price/parse-text', {
            method: 'POST',
            headers: { ...this.getAuthHeaders(), 'Content-Type': 'application/json' },
            body: JSON.stringify({ text, use_llm: useLlm || false })
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '品牌价格规格解析失败');
        }
        return resp.json();
    },

    /**
     * 解析品牌价格规格Excel（支持LLM语义识别）
     */
    async parseBrandPriceExcel(file, useLlm) {
        const formData = new FormData();
        formData.append('file', file);
        if (useLlm) {
            formData.append('use_llm', 'true');
        }

        const controller = new AbortController();
        const timeoutId = setTimeout(() => controller.abort(), 120000);
        let resp;
        try {
            resp = await fetch('api/quotation/brand-price/parse-excel', {
                method: 'POST',
                body: formData,
                headers: this.getAuthHeaders(),
                signal: controller.signal
            });
        } catch (err) {
            if (err && err.name === 'AbortError') {
                throw new Error('品牌价格Excel解析超时，请稍后重试');
            }
            throw err;
        } finally {
            clearTimeout(timeoutId);
        }

        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '品牌价格Excel解析失败');
        }

        const raw = await resp.text();
        try {
            return raw ? JSON.parse(raw) : {};
        } catch (e) {
            throw new Error('品牌价格Excel解析返回格式异常');
        }
    }
};
