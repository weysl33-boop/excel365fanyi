@echo off
echo ========================================
echo Excel翻译插件打包脚本
echo ========================================

REM 检查Node.js是否安装
node --version >nul 2>&1
if %errorlevel% neq 0 (
    echo 错误: 未检测到Node.js，请先安装Node.js 16.0或更高版本
    echo 下载地址: https://nodejs.org/
    pause
    exit /b 1
)

echo ✓ Node.js已安装

REM 检查npm是否可用
npm --version >nul 2>&1
if %errorlevel% neq 0 (
    echo 错误: npm不可用
    pause
    exit /b 1
)

echo ✓ npm已就绪

REM 安装依赖
echo.
echo 正在安装项目依赖...
npm install
if %errorlevel% neq 0 (
    echo 错误: 依赖安装失败
    pause
    exit /b 1
)

echo ✓ 依赖安装完成

REM 生成SSL证书
echo.
echo 正在生成SSL证书...
npx office-addin-dev-certs install
if %errorlevel% neq 0 (
    echo 警告: SSL证书生成失败，但不影响打包
)

REM 构建项目
echo.
echo 正在构建项目...
npm run build
if %errorlevel% neq 0 (
    echo 错误: 项目构建失败
    pause
    exit /b 1
)

echo ✓ 项目构建完成

REM 验证清单文件
echo.
echo 正在验证清单文件...
npx office-addin-validator manifest.xml
if %errorlevel% neq 0 (
    echo 警告: 清单文件验证失败，请检查manifest.xml
)

REM 创建发布包
echo.
echo 正在创建发布包...
if not exist "release" mkdir release
xcopy "dist\*" "release\" /E /Y /Q
copy "manifest.xml" "release\" /Y
copy "README.md" "release\" /Y
copy "INSTALL.md" "release\" /Y

echo ✓ 发布包创建完成

REM 显示安装说明
echo.
echo ========================================
echo 打包完成！
echo ========================================
echo.
echo 发布文件位置: %cd%\release\
echo.
echo Office 365安装步骤:
echo 1. 将release文件夹上传到Web服务器
echo 2. 修改manifest.xml中的URL为实际服务器地址
echo 3. 在Office 365中加载manifest.xml文件
echo.
echo 或者使用本地测试:
echo 1. 运行 npm start 启动本地服务器
echo 2. 在Excel中加载manifest.xml
echo.
echo ========================================

pause