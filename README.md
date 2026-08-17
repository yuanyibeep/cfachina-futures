# 期货公司基本信息一键抓取 Web 应用

打开网页，点击一个按钮，自动从中国期货业协会官网抓取全部期货公司的基本信息，并生成 Excel 文件下载。

数据来源：中国期货业协会官网公开信息公示（https://www.cfachina.org/informationpublicity/futurescompanyinformantionpublicity/qhgsjbqk/），接口为公开接口，无需密钥。

## 功能特点

- 一键抓取全部期货公司（数量动态获取，不写死 150 家，自动适应收购兼并、改名等情况）
- 两种抓取模式：全部抓取（14 列）或 仅注册资本（公司名称 + 注册资本 两列）
- 公司数量与名称不固定，以中期协 `compId` 为稳定主键
- 网页实时显示抓取进度（如「正在抓取第 35/120 家：某某期货」）
- 每请求自动重试（指数退避），间隔延时，避免被服务器封禁
- 生成 Excel（14 列），注册资本列使用数字格式（千位分隔符 + 2 位小数）
- 支持中途取消任务

## Excel 列说明

| 序号 | 列名 | 说明 |
|---|---|---|
| 1 | 序号 | 顺序号 1/2/3... |
| 2 | 公司编号 | 中期协内部 compId（跨改名稳定的身份标识） |
| 3 | 公司名称 | |
| 4 | 许可证号 | |
| 5 | 经营范围 | |
| 6 | 金融期货业务资格类别 | |
| 7 | 取得会员资格的期货交易所名称 | |
| 8 | 注册资本(元) | 数字格式 `#,##0.00` |
| 9 | 公司住所 | |
| 10 | 法定代表人 | |
| 11 | 办公地址和邮编 | |
| 12 | 客户服务及投诉电话 | |
| 13 | 公司网址 | |
| 14 | 公司电子邮箱 | |

> 「仅注册资本」模式下，Excel 只包含两列：`公司名称`、`注册资本(元)`（注册资本仍为数字格式，千位分隔符 + 2 位小数）。

## 本地运行

要求 Python 3.9+。

```bash
cd myweb
python3 -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

浏览器打开 http://localhost:5001 即可使用（macOS 上 5000 端口常被系统 AirPlay 占用，故默认使用 5001；也可用环境变量 `PORT` 覆盖，如 `PORT=8000 python app.py`）。

## 部署到云平台

### 方式一：Render（推荐，免费）

1. 将本项目推送到 GitHub/GitLab 仓库（需包含 `requirements.txt`）。
2. 打开 https://render.com 注册登录，点击 **New → Web Service**。
3. 连接你的仓库，按如下填写：
   - **Name**：任意，如 `cfachina-futures`
   - **Environment**：`Python 3`
   - **Build Command**：`pip install -r requirements.txt`
   - **Start Command**：`gunicorn -w 1 -t 300 app:app`
4. **Instance Type** 选 Free（免费实例）。
5. 点击 **Create Web Service**，等待部署完成后，打开分配的网址（形如 `https://cfachina-futures.onrender.com`）即可使用。

> 注意：必须使用 **单 worker**（`-w 1`），因为任务状态保存在进程内存中，多 worker 会导致进度与下载错乱。免费实例空闲时会休眠，首次访问可能稍慢属正常。

### 方式二：国内云服务器（阿里云 / 腾讯云轻量服务器）

以 Ubuntu 为例：

```bash
# 1. 安装依赖
sudo apt update
sudo apt install -y python3 python3-pip python3-venv nginx

# 2. 上传代码并创建虚拟环境
cd /opt
git clone <你的仓库地址> cfachina-futures
cd cfachina-futures
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt

# 3. 测试运行
python app.py          # 能访问 http://服务器IP:5001 即成功，Ctrl+C 停止

# 4. 配置 systemd 守护进程
sudo tee /etc/systemd/system/cfachina.service > /dev/null <<'EOF'
[Unit]
Description=CFACHINA Futures Scraper
After=network.target

[Service]
User=www-data
WorkingDirectory=/opt/cfachina-futures
ExecStart=/opt/cfachina-futures/venv/bin/gunicorn -w 1 -t 300 --bind 127.0.0.1:5001 app:app
Restart=always

[Install]
WantedBy=multi-user.target
EOF

sudo systemctl daemon-reload
sudo systemctl enable --now cfachina

# 5. Nginx 反向代理（把 80 端口转发到 5001）
sudo tee /etc/nginx/sites-available/cfachina > /dev/null <<'EOF'
server {
    listen 80;
    server_name _;
    location / {
        proxy_pass http://127.0.0.1:5001;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_read_timeout 300s;
    }
}
EOF

sudo ln -s /etc/nginx/sites-available/cfachina /etc/nginx/sites-enabled/
sudo nginx -t && sudo systemctl reload nginx
```

完成后访问 `http://服务器IP` 即可使用。如需 HTTPS，可再配置 certbot 免费证书。

### 方式三：Railway / Fly.io

与 Render 类似，均为「连接仓库 + 填写构建/启动命令」，Start Command 同样使用
`gunicorn -w 1 -t 300 app:app`。

## 常见问题

- **为什么进度里的总数会变化？** 总数 N 是从中期协接口实时读取的当前公司数量，不做写死，因此不同时间运行 N 可能不同。
- **抓取中途进程重启了怎么办？** 内存中的任务会丢失，重新点击「开始抓取」即可。
- **某一家抓取失败？** 程序会写入一行空数据并继续，进度中会显示失败数。
