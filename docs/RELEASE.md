# Excel Mapper AI 打包发布指南

## 方式一：PyInstaller 打包成 EXE（推荐）

### 打包步骤

1. **安装依赖**
   ```bash
   pip install pyinstaller
   ```

2. **运行打包脚本**
   
   双击 `build.bat` 或在命令行运行：
   ```bash
   pyinstaller build.spec --clean --noconfirm
   ```

3. **打包输出**
   
   打包完成后，可执行文件位于 `dist/ExcelMapper.exe`

### 发布文件结构

```
发布包/
├── ExcelMapper.exe      # 主程序（双击运行）
├── logs/                # 日志文件夹（自动创建）
└── format_configs/      # 配置文件夹（自动创建）
```

### 使用说明

1. 双击 `ExcelMapper.exe` 启动程序
2. 程序会自动打开浏览器访问 http://127.0.0.1:8000
3. 控制台窗口会显示运行日志
4. 按 `Ctrl+C` 或关闭控制台窗口停止程序

---

## 方式二：开发环境运行

### 安装依赖
```bash
pip install -r requirements.txt
```

### 启动服务
```bash
# 方式1：使用启动脚本（自动打开浏览器）
python run.py

# 方式2：直接使用 uvicorn
uvicorn app:app --host 127.0.0.1 --port 8000
```

---

## 方式三：Docker 部署

### Dockerfile
```dockerfile
FROM python:3.11-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

EXPOSE 8000

CMD ["uvicorn", "app:app", "--host", "0.0.0.0", "--port", "8000"]
```

### 构建和运行
```bash
docker build -t excel-mapper .
docker run -d -p 8000:8000 excel-mapper
```

---

## 注意事项

1. **端口占用**：默认使用 8000 端口，如被占用需修改
2. **文件权限**：确保程序对 logs、format_configs 文件夹有读写权限
3. **杀毒软件**：某些杀毒软件可能误报 PyInstaller 打包的 exe，需添加信任
