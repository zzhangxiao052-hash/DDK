#!/bin/bash
# 会议回执统计 - 一键部署脚本 (Ubuntu/Debian)
set -e

echo "===== 会议回执统计 部署脚本 ====="

# 1. 系统依赖
sudo apt-get update
sudo apt-get install -y python3 python3-pip python3-venv

# 2. 创建工作目录
APP_DIR="/opt/meeting-receipt"
sudo mkdir -p $APP_DIR
sudo cp -r . $APP_DIR/
sudo mkdir -p $APP_DIR/data

# 3. 虚拟环境
cd $APP_DIR
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt

# 4. 初始化数据（如果不存在）
if [ ! -f data/config.json ]; then
    echo "首次部署，将使用默认名单"
fi

# 5. systemd 服务
sudo tee /etc/systemd/system/meeting-receipt.service > /dev/null <<EOF
[Unit]
Description=Meeting Receipt Statistics
After=network.target

[Service]
Type=simple
User=www-data
Group=www-data
WorkingDirectory=$APP_DIR
ExecStart=$APP_DIR/venv/bin/gunicorn --bind 0.0.0.0:5000 --workers 2 --timeout 120 wsgi:app
Restart=always
RestartSec=3

[Install]
WantedBy=multi-user.target
EOF

sudo chown -R www-data:www-data $APP_DIR/data
sudo systemctl daemon-reload
sudo systemctl enable meeting-receipt
sudo systemctl start meeting-receipt

echo ""
echo "===== 部署完成 ====="
echo "访问地址: http://<服务器IP>:5000"
echo "管理后台: http://<服务器IP>:5000/"
echo "填写页面: http://<服务器IP>:5000/fill"
echo ""
echo "防火墙放行: sudo iptables -I INPUT -p tcp --dport 5000 -j ACCEPT"
echo "查看日志:   sudo journalctl -u meeting-receipt -f"
