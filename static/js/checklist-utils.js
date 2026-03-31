/**
 * 检点系统工具函数模块
 */

const ChecklistUtils = {
    /**
     * Base64转Blob
     * @param {string} base64 - Base64字符串
     * @param {string} mimeType - MIME类型
     * @returns {Blob}
     */
    base64ToBlob(base64, mimeType) {
        const binaryStr = atob(base64);
        const bytes = new Uint8Array(binaryStr.length);
        for (let i = 0; i < binaryStr.length; i++) {
            bytes[i] = binaryStr.charCodeAt(i);
        }
        return new Blob([bytes], { type: mimeType });
    },

    /**
     * 下载Blob为文件
     * @param {Blob} blob - Blob对象
     * @param {string} filename - 文件名
     */
    downloadBlob(blob, filename) {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        a.click();
        URL.revokeObjectURL(url);
    },

    /**
     * 格式化日期
     * @param {Date} date - 日期对象
     * @returns {string} YYYY-MM-DD格式
     */
    formatDate(date) {
        return date.toISOString().slice(0, 10);
    },

    /**
     * 验证文件类型
     * @param {File} file - 文件对象
     * @param {Array<string>} extensions - 允许的扩展名
     * @returns {boolean}
     */
    validateFileType(file, extensions) {
        if (!file) return false;
        return extensions.some(ext => file.name.toLowerCase().endsWith(ext));
    },

    /**
     * 获取状态文本
     * @param {string} status - 状态值
     * @returns {string}
     */
    getStatusText(status) {
        const map = {
            'pass': '✓ 通过',
            'fail': '✗ 失败',
            'warn': '⚠ 警告',
            'skip': '- 跳过'
        };
        return map[status] || status;
    },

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
    }
};
