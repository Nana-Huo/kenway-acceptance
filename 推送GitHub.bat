@echo off
chcp 65001 >nul
title Kenway 推送到 GitHub

echo.
echo  ============================================
echo   Kenway 验收单 - 推送到 GitHub
echo  ============================================
echo.
echo  正在推送 https://github.com/Nana-Huo/kenway-acceptance.git ...
echo.

cd /d "%~dp0"
git push -u origin main

if errorlevel 1 (
    echo.
    echo  [错误] 推送失败
    echo  如果要求登录，请用浏览器打开 https://github.com 登录 Nana-Huo 账号
    echo.
) else (
    echo.
    echo  [成功] 推送完成！
    echo  现在去 Render.com 部署： https://dashboard.render.com
    echo.
    echo  流程：New+ - Web Service - 选 GitHub 仓库 kenway-acceptance
    echo  Render 会自动识别 render.yaml 配置
    echo.
)
pause
