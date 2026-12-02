#!/bin/bash
set -e
cd "$(dirname "$0")"

# 加载 .env
if [ -f ".env" ]; then
  export $(grep -v '^#' .env | xargs)
fi

# 创建虚拟环境
if [ ! -d "venv" ]; then
  echo ">>> 创建虚拟环境..."
  python3 -m venv venv
fi
source venv/bin/activate

#echo ">>> 升级 pip ..."
#pip install --upgrade pip -i https://pypi.tuna.tsinghua.edu.cn/simple
#echo ">>> 安装依赖..."
#pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple --timeout 120 --retries 5 --only-binary=:all:

echo ""
echo "================================================"
echo "  服务启动：http://localhost:8000"
echo "  手机访问：http://<本机局域网IP>:8000"
echo "  健康检查：http://localhost:8000/health"
echo "================================================"
echo ""
export HF_ENDPOINT=https://hf-mirror.com
uvicorn main:app --host 127.0.0.1 --port 8000