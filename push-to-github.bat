@echo off
REM 推送到 GitHub 前请先设置你的用户名
REM 在下方替换 "你的GitHub用户名" 为实际用户名
set REPO_URL=https://github.com/momo0369/skill.git

cd /d "%~dp0"

echo Initializing git...
git init
git add .
git commit -m "feat: product-market-analysis skill - 深度产品市场分析报告生成器"

echo Adding remote...
git remote remove origin 2>nul
git remote add origin %REPO_URL%

echo Pushing to GitHub...
git branch -M main

REM 如果遇到认证问题，去 https://github.com/settings/tokens 生成一个 Personal Access Token
git push -u origin main --force

pause