# Excel翻译插件部署指南

## 📦 打包步骤

### 方法一：使用打包脚本（推荐）
1. 双击运行 `build.bat`（Windows命令提示符）或 `build.ps1`（PowerShell）
2. 等待自动完成依赖安装、构建和打包
3. 打包完成后，`release` 文件夹包含所有部署文件

### 方法二：手动打包
```bash
# 1. 安装依赖
npm install

# 2. 构建项目
npm run build

# 3. 创建发布文件夹
mkdir release
copy dist\* release\ /E
copy manifest.xml release\
copy README.md release\
```

## 🌐 部署到Web服务器

### 1. 上传文件
将 `release` 文件夹中的所有文件上传到Web服务器，例如：