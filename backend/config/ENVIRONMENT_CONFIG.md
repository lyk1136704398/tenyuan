# 环境配置说明

当前项目支持“同一套代码 + 不同环境配置文件”模式。

## 推荐方式

- 每个环境维护独立文件：
  - `env.dev.json`
  - `env.test.json`
  - `env.prod.json`
- 运维通过环境变量 `APP_CONFIG_PATH` 指定配置文件路径。

## 读取优先级

1. `APP_CONFIG_PATH` 指向的文件
2. 按 `APP_ENV` 推断的分环境文件（默认查找顺序如下）
   - `APP_ENV=dev` -> `env.dev.json` -> `env_config.json`
   - `APP_ENV=test` -> `env.test.json` -> `env_config.json`
   - `APP_ENV=production` -> `env.production.json` -> `env.prod.json` -> `env_config.json`
3. 若都不存在，启动时报错

> 说明：`env_config.json` 为兼容旧结构保留的回退文件。

## 源码运行示例（Windows PowerShell）

### 测试环境

```powershell
$env:APP_ENV = "test"
$env:APP_CONFIG_PATH = "D:\deploy\configs\excel-mapper\env.test.json"
py run.py
```

### 生产环境

```powershell
$env:APP_ENV = "production"
$env:APP_CONFIG_PATH = "D:\deploy\configs\excel-mapper\env.prod.json"
py run.py
```

## 配置文件结构（单环境）

```json
{
  "base_url": "https://www.dhub.com.cn",
  "license_url": "https://www.dhub.com.cn/software_licensing/softWare/getEncryPtionLicensingV6",
  "client_secret_url": "https://www.dhub.com.cn/oauth2/api/client/generateClientSecret",
  "token_url": "https://www4.dhub.com.cn/oauth2/api/token/generate",
  "auth_enabled": false,
  "llm": {
    "api_url": "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
  },
  "oss": {
    "enabled": true,
    "endpoint": "oss-cn-hangzhou-internal.aliyuncs.com",
    "access_key_id": "***",
    "access_key_secret": "***",
    "bucket_name": "hangzhou-exwinner-files",
    "path_prefix": "prod/exwinnerFiles",
    "bom_path_prefix": "prod/exwinnerFiles"
  }
}
```

## 注意事项

- 生产环境建议始终使用 `APP_CONFIG_PATH` 明确指向目标文件，避免误读默认文件。
- 配置文件中的密钥请由运维按权限管理，不要提交到公开仓库。
- 迁移期内旧 `env_config.json` 仍可使用，但建议逐步切换到单环境文件。
