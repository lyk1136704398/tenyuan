/**
 * 鉴权模块 - 许可证验证 + Token 管理
 * 1. 先验证许可证（License）
 * 2. 通过后自动获取、缓存、刷新 Token，供 API 模块使用
 */

// ==================== 许可证配置（支持调试动态注入） ====================
const DEFAULT_LICENSE_JSON_STR = '{"t":"eyJmIjoxNSwidiI6IjcuMC4yNS4wNzExIn0=.8eq0tXgua1ewWBu8tHGP7iyW++iXRb923DAXR0W0qC2bgCXkRRz70drA0KstMv3QmOQfcJ1OSxUNt3bvV8fNUShG4+mVBkGpn6GAL3c0laejn6oTnYlMaU8yf+8SJknSim1vc16SKNpjeeT+s/r0pr55MBIsmfAJrLKCBuHj+PO+58BcIQcpYlzjbirnA6Xv69+NCavyAKIKngd5mT8NSXu4VFpeYyzvDYNF6k4/cYqH8YPH9AYSO1WlULcC6XVCq915zAA+qXZ/WghnHmZAf2/Z4OZSUbnGZmR/Tu9bR9bud7PUjLOprSWwiJz9Ee9tVlEDODJSIZ495+rckLXyIRU+7WBw+3g/YE6eAuk26Ksf15MMO0mlsSBZEy4gJxQnrjvvaqhJHsUyl1q1ERZYHVeYnVIxv7EctNI4CBYnSiK4d5zCAU+56FdcmzewxwYU/HgoJ1X4gbqmetyqZbnYB7z3HTk604+WROk0Ot9PMsHHhfELf++hZBKNvDq5qw1d3ZPScXwNwuH8CZGXTRiWKeOz/SpOT4iSuZrXaKidiGuWm+GVb9/E19B4+AQziqGevGp9X3War0eyblUauW9mGdsdIzWbPEalLgZf5UXD0pz47bhoy4WgVtQDwE/8C/fuiJAFJyUoBlvJgoM7yfdmXYW83+ueIKkVtdsH5CsdNB7H3abRLzn0nFHZSFKx53Ew3Rv+nkLr4mray1tChgUB/KpYffnbNi0y61q4CO+9+D45OG25EPH8KyA3wQznZUCP.AJiCoG6a6k0krMvGURUGCkkpdGRNtubXDrS3A/BJJJo=","ticket":"67C06E6A3CE3A4C8C013AFFCD16DC5CAEA45BAB645A26A9AB2528D11E3E6347826FB06D02D9BF77901B5BD02C3FA64FD942A372E0242C5E033513A0D51B7CD115D8D82D6144FC963B4C45D7CFBDF7B13","memberId":"d0ccee51-1a5a-47dc-9f22-f6e12d21f9d1","tenantId":"0ba75127-1f38-4711-a91b-83ab0944ef8b"}';

function normalizeLicenseJsonStr(raw) {
    if (!raw || typeof raw !== 'string') return '';
    try {
        const obj = JSON.parse(raw);
        if (obj.tenantId && !obj.tenantID) obj.tenantID = obj.tenantId;
        if (obj.memberId && !obj.memberID) obj.memberID = obj.memberId;
        return JSON.stringify(obj);
    } catch (e) {
        return raw;
    }
}

function resolveLicenseJsonStr() {
    let license = '';

    // 1) 运行时注入（调试最方便）
    if (typeof window.__LICENSE_JSON_STR__ === 'string' && window.__LICENSE_JSON_STR__.trim()) {
        license = window.__LICENSE_JSON_STR__.trim();
    }

    // 2) 宿主程序注入（WinForm/内嵌壳）
    if (!license && window.frmImportAICabinetBom) {
        const getters = ['GetLicenseJsonStr', 'GetLicenseJson', 'GetLicenseData', 'GetLicense'];
        for (let i = 0; i < getters.length; i++) {
            const fnName = getters[i];
            if (typeof window.frmImportAICabinetBom[fnName] === 'function') {
                try {
                    const v = window.frmImportAICabinetBom[fnName]();
                    if (typeof v === 'string' && v.trim()) {
                        license = v.trim();
                        break;
                    }
                } catch (e) {
                    // ignore host getter failure
                }
            }
        }
    }

    // 3) 本地缓存
    if (!license) {
        try {
            const cached = window.localStorage.getItem('LICENSE_JSON_STR');
            if (cached && cached.trim()) license = cached.trim();
        } catch (e) {
            // ignore localStorage errors
        }
    }

    // 4) 内置默认
    if (!license) {
        license = DEFAULT_LICENSE_JSON_STR;
    }

    license = normalizeLicenseJsonStr(license);
    window.LICENSE_JSON_STR = license;
    return license;
}

// 导出一个稳定的获取入口，供其他脚本调用
window.getLicenseJsonStr = resolveLicenseJsonStr;
resolveLicenseJsonStr();

const AuthManager = {
    _token: null,
    _expiresAt: 0,
    _refreshing: null, // 防止并发刷新
    _bufferSeconds: 300, // 提前 5 分钟刷新
    _licenseVerified: false, // 许可证是否已通过
    _licenseError: null, // 许可证错误信息

    /**
     * API 基础路径
     */
    get basePath() {
        const isInEasyData = window.location.pathname.startsWith('/easydata/');
        return isInEasyData ? '/easydata/' : './';
    },

    /**
     * Token 接口路径
     */
    get tokenURL() {
        return this.basePath + 'api/token';
    },

    /**
     * 许可证验证接口路径
     */
    get licenseVerifyURL() {
        return this.basePath + 'api/license/verify';
    },

    /**
     * 许可证状态接口路径
     */
    get licenseStatusURL() {
        return this.basePath + 'api/license/status';
    },

    /**
     * 解码 JWT payload（不验证签名）
     */
    _decodePayload(token) {
        try {
            const parts = token.split('.');
            if (parts.length !== 3) return {};
            let payload = parts[1].replace(/-/g, '+').replace(/_/g, '/');
            while (payload.length % 4) payload += '=';
            return JSON.parse(atob(payload));
        } catch (e) {
            return {};
        }
    },

    /**
     * 验证许可证（将许可证 JSON 发送给后端验证）
     * @returns {Promise<boolean>} 是否通过
     */
    async verifyLicense() {
        try {
            const licenseData = resolveLicenseJsonStr();
            if (!licenseData) {
                this._licenseVerified = false;
                this._licenseError = '未提供许可证数据';
                return false;
            }
            const resp = await fetch(this.licenseVerifyURL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ licenseData }),
            });
            const body = await resp.json();
            if (resp.ok && body.code === 200) {
                this._licenseVerified = true;
                this._licenseError = null;
                return true;
            } else {
                this._licenseVerified = false;
                this._licenseError = body.msg || body.detail || '许可证验证失败';
                return false;
            }
        } catch (e) {
            this._licenseVerified = false;
            this._licenseError = '许可证验证请求异常: ' + e.message;
            return false;
        }
    },

    /**
     * 确保许可证已验证通过（只验一次，后续直接返回缓存结果）
     */
    async ensureLicense() {
        if (this._licenseVerified) return true;
        return await this.verifyLicense();
    },

    /**
     * 获取许可证错误信息
     */
    get licenseError() {
        return this._licenseError;
    },

    /**
     * 许可证是否通过
     */
    get licenseOk() {
        return this._licenseVerified;
    },

    /**
     * 从服务端获取 Token
     */
    async _fetchToken(forceRefresh = false) {
        // 先确保许可证通过
        const licenseOk = await this.ensureLicense();
        if (!licenseOk) {
            throw new Error(this._licenseError || '许可证验证未通过，无法获取 Token');
        }

        const url = this.tokenURL + (forceRefresh ? '?force_refresh=true' : '');
        const resp = await fetch(url, { method: 'POST' });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || '获取 Token 失败');
        }
        const body = await resp.json();
        if (body.code !== 200) {
            throw new Error(body.msg || '获取 Token 失败');
        }
        return body.data;
    },

    /**
     * 获取有效 Token（自动缓存和刷新）
     */
    async getToken() {
        const now = Math.floor(Date.now() / 1000);

        // Token 仍然有效，直接返回
        if (this._token && now < this._expiresAt - this._bufferSeconds) {
            return this._token;
        }

        // 防止并发请求同时刷新
        if (this._refreshing) {
            return this._refreshing;
        }

        this._refreshing = (async () => {
            try {
                const token = await this._fetchToken();
                this._token = token;
                const payload = this._decodePayload(token);
                this._expiresAt = payload.exp || (now + 7200);
                return token;
            } finally {
                this._refreshing = null;
            }
        })();

        return this._refreshing;
    },

    /**
     * 构建带鉴权的 fetch headers
     * @param {Object} extraHeaders - 额外的 headers
     * @returns {Object} 包含 Authorization 的 headers
     */
    async authHeaders(extraHeaders = {}) {
        const token = await this.getToken();
        return {
            'Authorization': `Bearer ${token}`,
            ...extraHeaders,
        };
    },

    /**
     * 带鉴权的 fetch 封装（自动重试一次：token 过期时刷新后重试）
     * @param {string} url - 请求地址
     * @param {Object} options - fetch options
     * @returns {Response}
     */
    async fetch(url, options = {}) {
        const headers = await this.authHeaders(options.headers || {});
        const newOptions = { ...options, headers };

        let resp = await fetch(url, newOptions);

        // 如果 401 则尝试刷新 token 后重试一次
        if (resp.status === 401) {
            this._token = null;
            this._expiresAt = 0;
            const retryHeaders = await this.authHeaders(options.headers || {});
            resp = await fetch(url, { ...options, headers: retryHeaders });
        }

        // 如果 403 许可证问题
        if (resp.status === 403) {
            this._licenseVerified = false;
            const body = await resp.clone().json().catch(() => ({}));
            if (body.detail && body.detail.includes('许可证')) {
                this._licenseError = body.detail;
            }
        }

        return resp;
    },

    /**
     * 清除缓存的 Token 和许可证状态
     */
    clearToken() {
        this._token = null;
        this._expiresAt = 0;
    },

    /**
     * 重置所有状态（包括许可证）
     */
    reset() {
        this._token = null;
        this._expiresAt = 0;
        this._licenseVerified = false;
        this._licenseError = null;
    }
};

// 导出到全局
window.AuthManager = AuthManager;
