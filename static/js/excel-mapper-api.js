/**
 * Excel Mapper AI - API 请求封装 (Vue2 版本)
 */

// 智能判断当前是否运行在 /easydata/ 路径下
const isInEasyData = window.location.pathname.startsWith('/easydata/');
const ROOT_PATH = isInEasyData ? '/easydata/' : './';

const ExcelMapperAPI = {
    _getLicenseData() {
        if (window.getLicenseJsonStr && typeof window.getLicenseJsonStr === 'function') {
            return window.getLicenseJsonStr();
        }
        if (typeof window.LICENSE_JSON_STR === 'string' && window.LICENSE_JSON_STR.trim()) {
            return window.LICENSE_JSON_STR.trim();
        }
        if (typeof LICENSE_JSON_STR !== 'undefined') {
            return LICENSE_JSON_STR;
        }
        return null;
    },

    /**
     * 将网络/请求错误转为友好提示
     * @private
     */
    _friendlyError(e, fallbackMsg) {
        if (!e) return fallbackMsg || '操作失败，请稍后重试';
        var msg = e.message || String(e);
        // 网络断开 / 无法连接 / Safari Load failed
        if (msg.indexOf('Failed to fetch') >= 0 || msg.indexOf('NetworkError') >= 0 || msg.indexOf('net::ERR_') >= 0 || msg.indexOf('Load failed') >= 0) {
            return '网络连接失败，请检查网络或服务是否正常';
        }
        // React Native / 部分 Edge/WebView2 版本的网络错误
        if (msg.indexOf('Network request failed') >= 0 || msg.indexOf('A network error occurred') >= 0) {
            return '网络连接失败，请检查网络或服务是否正常';
        }
        // AuthManager 在 token/许可证请求失败时包装的错误（网络断开时触发）
        if (msg.indexOf('许可证验证请求异常') >= 0 || msg.indexOf('获取 Token 失败') >= 0) {
            return '网络连接失败，请检查网络或服务是否正常';
        }
        // fetch 被中断
        if (msg.indexOf('AbortError') >= 0 || msg.indexOf('aborted') >= 0) {
            return '请求已取消';
        }
        // 超时
        if (msg.indexOf('timeout') >= 0 || msg.indexOf('Timeout') >= 0) {
            return '请求超时，请稍后重试';
        }
        // CORS 等
        if (msg.indexOf('CORS') >= 0 || msg.indexOf('cross-origin') >= 0) {
            return '网络请求受限，请联系管理员';
        }
        // 非网络错误：返回实际错误信息
        if (fallbackMsg && msg) {
            return fallbackMsg + ': ' + msg;
        }
        return msg || fallbackMsg || '操作失败，请稍后重试';
    },

    /**
     * 判断后端返回的 detail 是否为网络/连接类错误（如 OSS 断网、DNS 解析失败等）
     * @private
     */
    _isBackendNetworkError(detail) {
        if (!detail || typeof detail !== 'string') return false;
        return detail.indexOf('RequestError') >= 0 ||
               detail.indexOf('HTTPConnectionPool') >= 0 ||
               detail.indexOf('HTTPSConnectionPool') >= 0 ||
               detail.indexOf('Max retries exceeded') >= 0 ||
               detail.indexOf('NameResolutionError') >= 0 ||
               detail.indexOf('getaddrinfo failed') >= 0 ||
               detail.indexOf('ConnectionError') >= 0 ||
               detail.indexOf('ConnectTimeout') >= 0 ||
               detail.indexOf('Failed to establish') >= 0 ||
               detail.indexOf('Connection refused') >= 0;
    },

    /**
     * 安全解析响应错误信息
     * @private
     */
    async _parseResponseError(response, fallbackMsg) {
        try {
            var err = await response.json();
            var detail = err.detail || fallbackMsg;
            if (this._isBackendNetworkError(detail)) {
                return '服务暂时无法连接，请检查网络后重试';
            }
            return detail;
        } catch (e) {
            return fallbackMsg;
        }
    },

    /**
     * 上传并转换Excel
     * @param {File} file - Excel文件
     * @param {string} configName - 配置名称
     */
    async upload(file, configName = null) {
        const formData = new FormData();
        formData.append('file', file);
        if (configName) formData.append('config_name', configName);

        let response;
        try {
            response = await AuthManager.fetch(`${ROOT_PATH}upload`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '文件上传失败'));
        }
        
        if (!response.ok) {
            var detail = await this._parseResponseError(response, '处理失败');
            throw new Error(detail);
        }

        const filename = this._parseFilename(response.headers.get('Content-Disposition'));
        const blob = await response.blob();
        this._downloadBlob(blob, filename);
        return { success: true };
    },

    /**
     * 预览Excel文件
     * @param {File} file - Excel文件
     * @param {string} sheetName - Sheet名称
     */
    async preview(file, sheetName = null) {
        const formData = new FormData();
        formData.append('file', file);
        if (sheetName) formData.append('sheet_name', sheetName);
        
        let response;
        try {
            response = await AuthManager.fetch(`${ROOT_PATH}api/preview`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '文件预览失败'));
        }
        
        if (!response.ok) {
            var detail = await this._parseResponseError(response, '预览失败');
            throw new Error(detail);
        }
        
        return await response.json();
    },

    /**
     * 使用配置处理文件
     * @param {File} file - Excel文件
     * @param {Object} config - 配置对象
     */
    async processWithConfig(file, config) {
        const formData = new FormData();
        formData.append('file', file);
        formData.append('config', JSON.stringify(config));

        let response;
        try {
            response = await AuthManager.fetch(`${ROOT_PATH}api/process-with-config`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '文件处理失败'));
        }
        
        if (!response.ok) {
            var detail = await this._parseResponseError(response, '处理失败');
            throw new Error(detail);
        }
        
        const filename = this._parseFilename(response.headers.get('Content-Disposition'));
        const blob = await response.blob();
        this._downloadBlob(blob, filename);
        return { success: true };
    },

    /**
     * 保存配置
     * @param {Object} config - 配置对象
     */
    async saveConfig(config) {
        // include LICENSE_JSON_STR to help backend verify tenant/member if needed
        const payload = Object.assign({}, config, { licenseData: this._getLicenseData() });
        let response;
        try {
            response = await AuthManager.fetch(`${ROOT_PATH}api/save-config`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '保存配置失败'));
        }
        
        if (!response.ok) {
            var detail = await this._parseResponseError(response, '保存配置失败');
            throw new Error(detail);
        }
        
        return await response.json();
    },

    /**
     * 获取配置列表
     */
    async getConfigs() {
        const headers = {};
        const licenseData = this._getLicenseData();
        if (licenseData) headers['X-License-Data'] = licenseData;
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/configs`, { headers });
        } catch (e) {
            throw new Error(this._friendlyError(e, '获取配置列表失败'));
        }
        const data = await res.json();
        return data.configs || [];
    },

    /**
     * 获取指定配置
     * @param {string} name - 配置名称
     */
    async getConfig(name) {
        const headers = {};
        const licenseData = this._getLicenseData();
        if (licenseData) headers['X-License-Data'] = licenseData;
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/config/${encodeURIComponent(name)}`, { headers });
        } catch (e) {
            throw new Error(this._friendlyError(e, '获取配置失败'));
        }
        if (!res.ok) {
            var detail = await this._parseResponseError(res, '获取配置失败');
            throw new Error(detail);
        }
        return await res.json();
    },

    /**
     * 删除配置
     * @param {string} name - 配置名称
     */
    async deleteConfig(name) {
        const headers = {};
        const licenseData = this._getLicenseData();
        if (licenseData) headers['X-License-Data'] = licenseData;
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/config/${encodeURIComponent(name)}`, {
                method: 'DELETE',
                headers
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '删除配置失败'));
        }
        
        if (!res.ok) {
            var detail = await this._parseResponseError(res, '删除配置失败');
            throw new Error(detail);
        }
        
        return { success: true };
    },

    /**
     * 获取用户首选项
     */
    async getPreferences() {
        const headers = {};
        const licenseData = this._getLicenseData();
        if (licenseData) headers['X-License-Data'] = licenseData;
        try {
            const res = await AuthManager.fetch(`${ROOT_PATH}api/preferences`, { headers });
            if (!res.ok) return {};
            const data = await res.json();
            return data.preferences || {};
        } catch (e) {
            return {};
        }
    },

    /**
     * 保存用户首选项
     * @param {Object} preferences - 首选项对象
     */
    async savePreferences(preferences) {
        const payload = { preferences, licenseData: this._getLicenseData() };
        try {
            await AuthManager.fetch(`${ROOT_PATH}api/preferences`, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify(payload)
            });
        } catch (e) {
            // 首选项保存失败不阻断主流程，静默处理
            console.warn('保存首选项失败:', e);
        }
    },

    /**
     * 获取默认配置项
     */
    async getDefaults() {
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/defaults`);
        } catch (e) {
            throw new Error(this._friendlyError(e, '获取默认配置失败'));
        }
        if (!res.ok) {
            throw new Error('获取默认配置失败');
        }
        return await res.json();
    },

    /**
     * 智能检测Excel中最适合的Sheet（含BOM/柜体数据的Sheet）
     * @param {File} file - Excel文件
     * @returns {Promise<{best_sheet: string, sheets: string[], scores: Object}>}
     */
    async detectSheet(file) {
        const formData = new FormData();
        formData.append('file', file);
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/detect-sheet`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, 'Sheet检测失败'));
        }
        if (!res.ok) {
            var detail = await this._parseResponseError(res, '检测Sheet失败');
            throw new Error(detail);
        }
        return await res.json();
    },

    /**
     * AI向导分析：自动识别分类行、柜信息行、BOM表头行和列映射
     * @param {File} file - Excel文件
     * @param {string} sheetName - Sheet名称
     * @returns {Promise<{status: string, result: Object, sheet: string}>}
     */
    async wizardAiAnalyze(file, sheetName = null) {
        const formData = new FormData();
        formData.append('file', file);
        if (sheetName) formData.append('sheet_name', sheetName);
        let res;
        try {
            res = await AuthManager.fetch(`${ROOT_PATH}api/wizard-ai-analyze`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, 'AI分析失败'));
        }
        if (!res.ok) {
            var detail = await this._parseResponseError(res, 'AI分析失败');
            throw new Error(detail);
        }
        return await res.json();
    },

    /**
     * 导出为导入JSON格式
     * @param {File} file - Excel文件
     * @param {Object} config - 配置对象
     */
    async exportToImportJson(file, config) {
        const formData = new FormData();
        formData.append('file', file);
        formData.append('config', JSON.stringify(config));

        let response;
        try {
            response = await AuthManager.fetch(`${ROOT_PATH}api/export-import-json`, {
                method: 'POST',
                body: formData
            });
        } catch (e) {
            throw new Error(this._friendlyError(e, '导出失败'));
        }
        
        if (!response.ok) {
            var detail = await this._parseResponseError(response, '导出失败');
            throw new Error(detail);
        }
        
        // 直接返回JSON数据而不是下载文件
        return await response.json();
    },
    
    /**
     * 解析Content-Disposition中的文件名
     * @private
     */
    _parseFilename(disposition) {
        if (!disposition) return 'output.xlsx';
        
        // UTF-8 编码的文件名
        const utf8Match = disposition.match(/filename\*=UTF-8''(.+?)(?:;|$)/i);
        if (utf8Match) return decodeURIComponent(utf8Match[1]);
        
        // 普通文件名
        const simpleMatch = disposition.match(/filename=["']?(.+?)["']?(?:;|$)/);
        if (simpleMatch) return simpleMatch[1];
        
        return 'output.xlsx';
    },

    /**
     * 下载Blob为文件
     * @private
     */
    _downloadBlob(blob, filename) {
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        window.URL.revokeObjectURL(url);
    }
};

// 导出到全局
window.ExcelMapperAPI = ExcelMapperAPI;
