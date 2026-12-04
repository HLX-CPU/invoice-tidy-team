# 票整 · 团队收票入口

给小队或科室用的发票收集网页：队员提交**一张发票 + 这张发票对应的实物照片**，服务自动把 PDF 转成高清 PNG、把同笔的实物照配对，并按 `序号-金额` 统一命名归档，负责人一键导出可以直接交财务的扁平 ZIP。

> 不是 OCR 通用工具，也不是报销系统。它只做一件事：让全队把票交齐、交对、命名一致。

## 它解决什么

- **PDF 自动转图**：逐页 250 DPI 转 PNG；扫描件和截图走离线 OCR。
- **自动配对**：配对依据是「同一笔提交」，不猜语义，所以不需要把发票发给任何第三方 API。
- **统一命名**：`<序号>-<价税合计>.png`，实物照 `-实物.jpg`、`-实物-2.jpg`，多页 `-01`/`-02`。
- **多人不撞号**：SQLite `BEGIN IMMEDIATE` + 目录原子 `rename`；4 个并发提交也不会重号。
- **双查重**：同批次按发票号和原件 SHA256 拦截重复提交，重复点击幂等。
- **交付目录干净**：原件、账本、日志都在 `data/`，`归档/` 里只有图片。

## 归档长这样

```
归档/
  2026-12-团队采购/
    1-31.72/
      1-31.72.png
      1-31.72-实物.jpg
      1-31.72-实物-2.jpg
    2-128.00/
      2-128.00.png
```

每笔一个纯图片子目录，保证中途失败不会露出「半套」文件；导出 ZIP 时默认压平到同一层，方便直接发财务。

## 快速开始（Windows）

需要 Python 3.13+。

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
powershell -ExecutionPolicy Bypass -File start.ps1
```

打开 <http://127.0.0.1:18765>。首次启动会在 `data/access.json` 生成两个口令：

- `team_token`：给队员的入口口令
- `admin_token`：负责人看汇总、下载 ZIP 用，不要外发

## Docker

```bash
docker compose up -d --build
```

Compose 只把端口绑在 `127.0.0.1:18765`，前面套一层 HTTPS 反向代理再给队员。反向代理的上传上限要放到 60 MB 以上，读写超时建议 180 秒。

## 配置

| 变量 | 默认 | 说明 |
| --- | --- | --- |
| `TEAM_TOKEN` | `data/access.json` | 队员口令 |
| `ADMIN_TOKEN` | `data/access.json` | 管理员口令 |
| `HOST` | `127.0.0.1` | 监听地址 |
| `PORT` | `18765` | 监听端口 |

口令比较用 `secrets.compare_digest`，页面不回显、日志不记录。`data/` 和 `归档/` 已被 `.gitignore` 排除，**不要把真实票据提交进仓库**。

## 使用流程

1. 队员填姓名和批次，选 1 张发票、1~12 张实物照。
2. 服务识别金额和 20 位发票号，队员在页面上核对（识别不全可以手填）。
3. 确认后落盘，返回序号和文件名。
4. 负责人在页面底部看批次汇总、下载纯图片 ZIP。

## 已知限制（有意为之）

- **不做 AI 混传配对**。队员的真实动作是「一票一照同一笔交」，配对关系在提交时就确定了；让模型猜「哪张照片配哪张票」既多花钱，又要把含税号、开户行的发票发给第三方。目前不支持把一堆发票和一堆照片混着传。
- 只接受**正金额**和 **20 位全电发票号**；红字发票、旧式 8 位号码未支持。
- 实物照 **1~12 张**，不支持 0 张。交通、软件类没有实物的票据需要先改代码。
- OCR：Windows 用系统自带 `Windows.Media.Ocr`（零依赖，但每次调用会起一个 PowerShell 进程）；Linux 容器没有中文 OCR，扫描件需要人工填。装 `rapidocr` 可以跨平台，但依赖较重，没有列进 `requirements.txt`。
- **单实例** SQLite。数据库和文件系统不是分布式事务，极端掉电可能留下孤立目录；续编扫描会跳过它，但需要人工对照原件核对。
- 只有团队口令，没有逐人账号；`提交人` 是自由文本。

## 测试

```powershell
.venv\Scripts\python -X utf8 -m unittest discover -s tests -v
```

三个离线场景：多页 + 多图 + ZIP + 幂等、4 并发编号与重启、非法输入/权限/回执校验。测试全部使用合成发票和合成照片，不依赖任何真实票据。

服务跑起来之后，还可以做一次真实 HTTP 冒烟：

```powershell
.venv\Scripts\python tests\live_probe.py
```

它会写入一笔随机命名的「冒烟-xxxxxxxx」批次。服务不在默认地址或数据目录时，用 `INVOICETIDY_URL` / `INVOICETIDY_ACCESS` 指定。

## 许可

MIT，见 [LICENSE](LICENSE)。

运行时依赖里 **PyMuPDF 是 AGPL-3.0 / 商业双许可**：自己内部用没问题，对外分发或商用请自行评估。`app/vendor/invoice_kit.py` 沿用其 MIT 许可（见 `app/vendor/LICENSE`）。
