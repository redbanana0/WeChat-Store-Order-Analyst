#!/bin/bash

# 1. 获取当前脚本所在的目录，并进入该目录
cd "$(dirname "$0")"

# 2. 激活虚拟环境（如果你的环境叫 venv 或者 .venv，这里都能自动识别）
if [ -d ".venv" ]; then
    source .venv/bin/activate
elif [ -d "venv" ]; then
    source venv/bin/activate
else
    echo "⚠️ 未找到虚拟环境，尝试使用系统 Python..."
fi

# 3. 运行你的主程序
python3 main.py

# 4. 运行完毕后暂停，让你看清楚生成的汇总数据或报错信息
echo ""
echo "========================================="
echo "✅ 运行完毕！结果已生成，按任意键关闭窗口..."
read -n 1 -s