#!/bin/bash
# GitHub 部署脚本

set -e

REPO_NAME="excel-merger"
GITHUB_USER="GKPY2021"
REPO_URL="https://github.com/${GITHUB_USER}/${REPO_NAME}.git"

echo "================================"
echo "商品部货盘数据整理工具 - GitHub部署"
echo "================================"
echo ""
echo "仓库地址: ${REPO_URL}"
echo ""

# 检查是否有远程仓库配置
if git remote get-url origin &>/dev/null; then
    echo "已有远程仓库配置: $(git remote get-url origin)"
    echo ""
    read -p "是否推送? (y/n) " -n 1 -r
    echo
    if [[ $REPLY =~ ^[Yy]$ ]]; then
        git push -u origin main
        echo ""
        echo "✅ 推送成功!"
        echo "访问: ${REPO_URL}"
    fi
else
    echo "请选择部署方式:"
    echo ""
    echo "1. 使用 GitHub CLI (gh)"
    echo "2. 手动创建仓库"
    echo ""
    read -p "请选择 (1/2): " choice

    if [[ $choice == "1" ]]; then
        if command -v gh &>/dev/null; then
            gh repo create ${REPO_NAME} --public --description "商品部货盘数据整理工具 - 智能识别并合并多个供应商Excel格式的货盘数据"
            git remote add origin ${REPO_URL}
            git push -u origin main
            echo ""
            echo "✅ 推送成功!"
            echo "访问: ${REPO_URL}"
        else
            echo "❌ GitHub CLI 未安装，请选择方式 2"
        fi
    else
        echo ""
        echo "================================"
        echo "手动部署步骤:"
        echo "================================"
        echo ""
        echo "1. 打开浏览器访问:"
        echo "   https://github.com/new"
        echo ""
        echo "2. 创建新仓库:"
        echo "   - Repository name: ${REPO_NAME}"
        echo "   - Description: 商品部货盘数据整理工具 - 智能识别并合并多个供应商Excel格式的货盘数据"
        echo "   - Public/Private: Public"
        echo "   - 不初始化README"
        echo ""
        echo "3. 创建后，运行以下命令:"
        echo ""
        echo "   git remote add origin ${REPO_URL}"
        echo "   git push -u origin main"
        echo ""
        echo "4. 推送完成后访问:"
        echo "   ${REPO_URL}"
        echo ""
    fi
fi
