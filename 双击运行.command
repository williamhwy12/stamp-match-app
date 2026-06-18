#!/bin/bash
# ============================================
# 🔖 智能盖章页匹配 — Mac 双击运行
# ============================================

cd "$(dirname "$0")"

clear
echo ""
echo "   🔖 智能盖章页匹配"
echo "   =================="
echo ""

# ----- 检查 & 安装依赖 -----
echo "📦 检查运行环境..."
MISSING=""
python3 -c "import docx" 2>/dev/null     || MISSING="$MISSING python-docx"
python3 -c "import PIL" 2>/dev/null       || MISSING="$MISSING Pillow"
python3 -c "import lxml" 2>/dev/null      || MISSING="$MISSING lxml"
python3 -c "import fitz" 2>/dev/null      || MISSING="$MISSING PyMuPDF"
python3 -c "import imagehash" 2>/dev/null || MISSING="$MISSING imagehash"
python3 -c "import docx2pdf" 2>/dev/null  || MISSING="$MISSING docx2pdf"

if [ -n "$MISSING" ]; then
    echo "   正在安装必要组件，约 1-2 分钟..."
    pip3 install $MISSING -q 2>&1 | tail -1
fi
echo "   ✅ 环境就绪"
echo ""

# ----- 选择 PDF -----
echo "   📄 请选择「盖章页汇总 PDF」文件..."
PDF_PATH=$(osascript -e 'tell application "System Events" to activate' \
    -e 'POSIX path of (choose file with prompt "第1步：选择盖章页 PDF 文件" of type {"com.adobe.pdf"})' 2>/dev/null)

if [ -z "$PDF_PATH" ]; then
    echo "   ❌ 未选择 PDF，已退出"
    read -p "按回车键关闭..." dummy
    exit 1
fi
echo "   ✅ $(basename "$PDF_PATH")"
echo ""

# ----- 选择 Word 文件夹 -----
echo "   📁 请选择「Word 文档」所在文件夹..."
WORD_DIR=$(osascript -e 'tell application "System Events" to activate' \
    -e 'POSIX path of (choose folder with prompt "第2步：选择 Word 文档所在文件夹")' 2>/dev/null)

if [ -z "$WORD_DIR" ]; then
    echo "   ❌ 未选择文件夹，已退出"
    read -p "按回车键关闭..." dummy
    exit 1
fi
DOC_COUNT=$(ls "$WORD_DIR"/*.{docx,doc} 2>/dev/null | wc -l | tr -d ' ')
echo "   ✅ $(basename "$WORD_DIR")（共 $DOC_COUNT 个文件）"
echo ""

# ----- 开始匹配 -----
echo "   🚀 开始匹配..."
echo "   =================="
echo ""

python3 "$(dirname "$0")/stamp_match.py" \
    --pdf "$PDF_PATH" \
    --words "$WORD_DIR"

# ----- 打开结果 -----
OUTPUT_DIR="$(dirname "$WORD_DIR")/盖章页匹配结果"
if [ -d "$OUTPUT_DIR" ]; then
    echo ""
    echo "   ✅ 完成！正在打开结果文件夹..."
    open "$OUTPUT_DIR"
fi

echo ""
read -p "按回车键关闭窗口..." dummy
