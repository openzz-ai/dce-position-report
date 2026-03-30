---
name: dce-position-report
description: 大商所玉米持仓排名日报。当用户说"持仓报告"、"持仓排名"、"玉米持仓"、"跑一下持仓"、"大商所数据"、"c2605持仓"、"c2609持仓"，或提到下载大商所持仓排名数据时，必须触发此技能。
---

# 大商所持仓排名日报

## 环境
运行在 NAS 上的 Claude Code 环境。脚本位于本 skill 目录下 `scripts/dce_fetcher.py`。

## 工作流程

### 步骤 1：确认参数
- **日期**：从用户消息提取。未指定则用最近交易日（周六→周五，周日→周五）
- **合约**：默认 `c2605`，用户指定则替换
- **输出目录**：默认当前工作目录。用户指定路径则用用户的

### 步骤 2：确定脚本路径并运行
```bash
# 装依赖（已装则秒过）
pip3 install requests pandas openpyxl lxml -q 2>/dev/null || pip3 install requests pandas openpyxl lxml --break-system-packages -q 2>/dev/null

# 找到脚本路径（skill 目录下）
SCRIPT="$(dirname "$(find ~/.claude/skills/dce-position-report -name dce_fetcher.py 2>/dev/null | head -1)")/dce_fetcher.py"

# 运行
python3 "$SCRIPT" --date {YYYYMMDD} --contract {合约} --output {输出目录}
```

替换 `{YYYYMMDD}` 为日期如 `20260328`，`{合约}` 为合约代码，`{输出目录}` 为输出路径。

### 步骤 3：读取结果
脚本末尾输出 JSON 摘要。

**成功**：1-2句话汇报净多头方向 + 文件位置
**失败**：提示原因（非交易日/网络/脚本缺失）

## 规则
- **禁止在对话中手动解析数据**，交给脚本
- **禁止修改脚本**，直接执行
- 回复3句以内
