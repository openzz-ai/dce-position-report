# 大商所持仓排名日报 · Claude Code Skill

每日自动抓取大连商品交易所玉米期货持仓排名数据（前20名会员），生成 Excel 报表 + HTML 可视化日报。

## 安装

### 方式1：git clone（推荐）

```bash
git clone https://github.com/openzz-ai/dce-position-report.git /tmp/dce-skill
bash /tmp/dce-skill/install.sh
rm -rf /tmp/dce-skill
```

### 方式2：一行命令远程安装

```bash
bash <(curl -sL https://raw.githubusercontent.com/openzz-ai/dce-position-report/main/install.sh)
```

> 安装后 Skill 会部署到 `~/.claude/skills/dce-position-report/`

## 使用

安装完成后，对 Claude Code 说：

| 提示词 | 说明 |
|--------|------|
| `跑一下今天的持仓报告` | 自动判断最近交易日 |
| `帮我看下3月28号的玉米持仓排名` | 指定日期 |
| `c2605 持仓数据，日期20260328` | 指定合约+日期 |
| `用c2609跑一下持仓排名` | 切换合约 |
| `跑持仓报告，保存到 /data/futures/` | 指定输出路径 |

## 输出

每次运行生成两个文件：

- `玉米c2605持仓排名_20260328.xlsx` — 4个Sheet（成交量排名、持买单量、持卖单量、多空对比）
- `每日持仓报告.html` — 交互式仪表板（KPI卡片 + 图表 + 表格）

## 手动运行

```bash
python3 ~/.claude/skills/dce-position-report/scripts/dce_fetcher.py \
  --date 20260328 \
  --contract c2605 \
  --output ./
```

参数说明：
- `--date` 必填，格式 YYYYMMDD
- `--contract` 可选，默认 c2605
- `--output` 可选，默认当前目录

## 依赖

Python 3.8+ 和以下库（安装脚本会自动处理）：

```
requests pandas openpyxl lxml
```

## 注意事项

- 仅交易日有数据，周末/节假日会提示无数据
- 合约到期后需指定新合约（如 c2609）
- 数据来源：大连商品交易所官网公开数据
