@echo off
rem ============================================================
rem 首次推送代码到 GitHub 私有仓库（只需运行一次）
rem 前置：先在 GitHub 网页新建一个空的私有仓库，例如 work-platform
rem       （不要勾选 README / .gitignore / license，保持完全空）
rem ============================================================
cd /d "%~dp0"
set /p REPOURL="请输入你的 GitHub 仓库地址(https://github.com/用户名/仓库名.git): "
echo.
echo 正在关联远程仓库...
git remote remove origin 2>nul
git remote add origin %REPOURL%
git branch -M main
echo 正在推送...
git push -u origin main
echo.
echo 若上面提示输入账号：用户名填 GitHub 用户名，密码填 Personal Access Token(不是登录密码)。
echo 推送成功后，其它电脑的 WorkBuddy 即可 clone 此仓库进行迭代。
pause
