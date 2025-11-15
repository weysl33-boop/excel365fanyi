Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Excel翻译插件打包脚本" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# 检查Node.js是否安装
try {
    $nodeVersion = node --version
    Write-Host "✓ Node.js已安装: $nodeVersion" -ForegroundColor Green
} catch {
    Write-Host "错误: 未检测到Node.js，请先安装Node.js 16.0或更高版本" -ForegroundColor Red
    Write-Host "下载地址: https://nodejs.org/" -ForegroundColor Yellow
    Read-Host "按任意键退出"
    exit 1
}

# 检查npm是否可用
try {
    $npmVersion = npm --version
    Write-Host "✓ npm已就绪: $npmVersion" -ForegroundColor Green
} catch {
    Write-Host "错误: npm不可用" -ForegroundColor Red
    Read-Host "按任意键退出"
    exit 1
}

# 安装依赖
Write-Host "" -ForegroundColor White
Write-Host "正在安装项目依赖..." -ForegroundColor Yellow
npm install
if ($LASTEXITCODE -ne 0) {
    Write-Host "错误: 依赖安装失败" -ForegroundColor Red
    Read-Host "按任意键退出"
    exit 1
}
Write-Host "✓ 依赖安装完成" -ForegroundColor Green

# 生成SSL证书
Write-Host "" -ForegroundColor White
Write-Host "正在生成SSL证书..." -ForegroundColor Yellow
npx office-addin-dev-certs install
if ($LASTEXITCODE -ne 0) {
    Write-Host "警告: SSL证书生成失败，但不影响打包" -ForegroundColor Yellow
}

# 构建项目
Write-Host "" -ForegroundColor White
Write-Host "正在构建项目..." -ForegroundColor Yellow
npm run build
if ($LASTEXITCODE -ne 0) {
    Write-Host "错误: 项目构建失败" -ForegroundColor Red
    Read-Host "按任意键退出"
    exit 1
}
Write-Host "✓ 项目构建完成" -ForegroundColor Green

# 验证清单文件
Write-Host "" -ForegroundColor White
Write-Host "正在验证清单文件..." -ForegroundColor Yellow
npx office-addin-validator manifest.xml
if ($LASTEXITCODE -ne 0) {
    Write-Host "警告: 清单文件验证失败，请检查manifest.xml" -ForegroundColor Yellow
}

# 创建发布包
Write-Host "" -ForegroundColor White
Write-Host "正在创建发布包..." -ForegroundColor Yellow
if (!(Test-Path "release")) {
    New-Item -ItemType Directory -Path "release" | Out-Null
}
Copy-Item -Path "dist\*" -Destination "release\" -Recurse -Force
Copy-Item -Path "manifest.xml" -Destination "release\" -Force
Copy-Item -Path "README.md" -Destination "release\" -Force
if (Test-Path "INSTALL.md") {
    Copy-Item -Path "INSTALL.md" -Destination "release\" -Force
}
Write-Host "✓ 发布包创建完成" -ForegroundColor Green

# 显示安装说明
Write-Host "" -ForegroundColor White
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "打包完成！" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "" -ForegroundColor White
Write-Host "发布文件位置: $((Get-Location).Path)\release\" -ForegroundColor Cyan
Write-Host "" -ForegroundColor White
Write-Host "Office 365安装步骤:" -ForegroundColor Yellow
Write-Host "1. 将release文件夹上传到Web服务器" -ForegroundColor White
Write-Host "2. 修改manifest.xml中的URL为实际服务器地址" -ForegroundColor White
Write-Host "3. 在Office 365中加载manifest.xml文件" -ForegroundColor White
Write-Host "" -ForegroundColor White
Write-Host "或者使用本地测试:" -ForegroundColor Yellow
Write-Host "1. 运行 npm start 启动本地服务器" -ForegroundColor White
Write-Host "2. 在Excel中加载manifest.xml" -ForegroundColor White
Write-Host "" -ForegroundColor White
Write-Host "========================================" -ForegroundColor Cyan

Read-Host "按任意键退出"