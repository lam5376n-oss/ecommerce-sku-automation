@echo off
chcp 65001 >nul
title 商品上下架 一键运行
cd /d %~dp0
set "NODE=node"
if not exist "%NODE%" set "NODE=node"
if "%NODE%"=="node" (
  where node >nul 2>nul || (echo 没找到 node，请先安装 Node.js 或修改本脚本里的 NODE 路径 & pause & exit /b)
)
"%NODE%" probe_flow.js
echo.
echo ===== 运行结束 =====
pause
