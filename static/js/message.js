/**
 * 消息提示组件 - 类似 Element UI 的 Message
 */

const Message = {
    // 消息容器
    container: null,
    // 消息ID计数器
    idCounter: 0,
    // Z-index基数
    zIndexBase: 9999,

    /**
     * 初始化消息容器
     */
    init() {
        if (this.container) return;
        
        this.container = document.createElement('div');
        this.container.className = 'message-container';
        this.container.style.cssText = `
            position: fixed;
            top: 20px;
            left: 50%;
            transform: translateX(-50%);
            z-index: ${this.zIndexBase};
            pointer-events: none;
        `;
        document.body.appendChild(this.container);
    },

    /**
     * 显示消息
     * @param {Object} options - 配置选项
     */
    show(options) {
        this.init();
        
        const {
            message = '',
            type = 'info',
            duration = 5000,
            showClose = false,
            onClose = null
        } = typeof options === 'string' ? { message: options } : options;

        const id = ++this.idCounter;
        const messageEl = this.createMessageElement(id, message, type, showClose);
        
        this.container.appendChild(messageEl);
        
        // 触发动画
        setTimeout(function() {
            messageEl.classList.add('message-show');
        }, 10);

        // 自动关闭
        if (duration > 0) {
            setTimeout(function() {
                Message.close(id, messageEl, onClose);
            }, duration);
        }

        return {
            close: function() { 
                Message.close(id, messageEl, onClose);
            }
        };
    },

    /**
     * 创建消息元素
     */
    createMessageElement(id, message, type, showClose) {
        const el = document.createElement('div');
        el.className = 'message message-' + type;
        el.dataset.id = id;
        el.style.cssText = 'pointer-events: auto;';

        // 图标
        const icons = {
            success: '✓',
            error: '✕',
            warning: '!',
            info: 'ℹ'
        };

        const icon = icons[type] || icons.info;

        el.innerHTML = 
            '<div class="message-content">' +
                '<span class="message-icon">' + icon + '</span>' +
                '<span class="message-text">' + message + '</span>' +
                (showClose ? '<span class="message-close">×</span>' : '') +
            '</div>';

        // 关闭按钮事件
        if (showClose) {
            el.querySelector('.message-close').addEventListener('click', function() {
                Message.close(id, el);
            });
        }

        return el;
    },

    /**
     * 关闭消息
     */
    close(id, messageEl, onClose) {
        if (!messageEl || !messageEl.parentNode) return;

        messageEl.classList.remove('message-show');
        messageEl.classList.add('message-hide');

        setTimeout(function() {
            if (messageEl.parentNode) {
                messageEl.parentNode.removeChild(messageEl);
            }
            if (onClose) onClose();
        }, 300);
    },

    /**
     * 成功消息
     */
    success(message, duration) {
        return this.show({ message: message, type: 'success', duration: duration });
    },

    /**
     * 错误消息
     */
    error(message, duration) {
        return this.show({ message: message, type: 'error', duration: duration });
    },

    /**
     * 警告消息
     */
    warning(message, duration) {
        return this.show({ message: message, type: 'warning', duration: duration });
    },

    /**
     * 信息消息
     */
    info(message, duration) {
        return this.show({ message: message, type: 'info', duration: duration });
    }
};

/**
 * 确认对话框组件 - 类似 Element UI 的 MessageBox
 */
const MessageBox = {
    // 当前对话框元素
    currentBox: null,
    // Z-index基数
    zIndexBase: 10000,

    /**
     * 显示确认对话框
     * @param {Object} options - 配置选项
     * @returns {Promise<boolean>} - 用户选择结果
     */
    confirm(options) {
        var self = this;
        
        return new Promise(function(resolve) {
            // 如果已有对话框，先关闭
            if (self.currentBox) {
                self.close(false, resolve);
                return;
            }

            var config = typeof options === 'string' ? {
                message: options,
                title: '提示',
                confirmButtonText: '确定',
                cancelButtonText: '取消',
                type: 'warning'
            } : {
                message: options.message || '',
                title: options.title || '提示',
                confirmButtonText: options.confirmButtonText || '确定',
                cancelButtonText: options.cancelButtonText || '取消',
                type: options.type || 'warning'
            };

            self.currentBox = self.createBoxElement(config, resolve);
            document.body.appendChild(self.currentBox);

            // 触发动画
            setTimeout(function() {
                self.currentBox.classList.add('messagebox-show');
            }, 10);
        });
    },

    /**
     * 创建对话框元素
     */
    createBoxElement(config, resolve) {
        var self = this;
        
        // 遮罩层
        var overlay = document.createElement('div');
        overlay.className = 'messagebox-overlay';

        // 对话框
        var box = document.createElement('div');
        box.className = 'messagebox';

        // 图标
        var icons = {
            success: '✓',
            error: '✕',
            warning: '!',
            info: 'ℹ'
        };
        var icon = icons[config.type] || icons.info;

        box.innerHTML = 
            '<div class="messagebox-header">' +
                '<div class="messagebox-title">' + config.title + '</div>' +
            '</div>' +
            '<div class="messagebox-content">' +
                '<div class="messagebox-icon messagebox-icon-' + config.type + '">' + icon + '</div>' +
                '<div class="messagebox-message">' + config.message + '</div>' +
            '</div>' +
            '<div class="messagebox-footer">' +
                '<button class="messagebox-btn messagebox-btn-cancel">' + config.cancelButtonText + '</button>' +
                '<button class="messagebox-btn messagebox-btn-confirm">' + config.confirmButtonText + '</button>' +
            '</div>';

        overlay.appendChild(box);

        // 绑定事件
        var cancelBtn = box.querySelector('.messagebox-btn-cancel');
        var confirmBtn = box.querySelector('.messagebox-btn-confirm');

        cancelBtn.addEventListener('click', function() {
            self.close(false, resolve);
        });

        confirmBtn.addEventListener('click', function() {
            self.close(true, resolve);
        });

        // 点击遮罩关闭
        overlay.addEventListener('click', function(e) {
            if (e.target === overlay) {
                self.close(false, resolve);
            }
        });

        return overlay;
    },

    /**
     * 关闭对话框
     */
    close(result, resolve) {
        var self = this;
        
        if (!self.currentBox) return;

        self.currentBox.classList.remove('messagebox-show');
        self.currentBox.classList.add('messagebox-hide');

        setTimeout(function() {
            if (self.currentBox && self.currentBox.parentNode) {
                self.currentBox.parentNode.removeChild(self.currentBox);
            }
            self.currentBox = null;
            resolve(result);
        }, 300);
    }
};

// 导出到全局
window.Message = Message;
window.MessageBox = MessageBox;

