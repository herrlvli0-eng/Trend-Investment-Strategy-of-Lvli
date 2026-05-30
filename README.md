# Trend Investment Strategy of Lvli

中文名：夹头策略 SEPA 核心包

本包用于在另一台电脑部署 A 股/港股通 SEPA 交易前置闸门和全 A 筛选逻辑。

> 免责声明：本项目只提供趋势筛选、交易纪律和复盘工具，不构成投资建议，不预测收益，不自动下单。

## 包含内容

- `a-share-sepa-strategy/SKILL.md`：策略规则说明。
- `a-share-sepa-strategy/build_tushare_sepa_dataset.py`：生成 A 股/港股通正式样表。
- `a-share-sepa-strategy/run_trade_gate_top10.py`：从正式样表中生成交易前闸门 Top10 复核。
- `a-share-sepa-strategy/run_full_a_sepa_screen.py`：全 A 收盘后 SEPA 候选每日筛选。
- `examples/`：示例 Excel 输出和规则母表。

## 安装

需要 Python 3.10+，建议使用虚拟环境。

```bash
cd jiatou-sepa-core
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

配置 Tushare Token。不要把 token 写进代码或压缩包，直接在终端设置环境变量：

```bash
export TUSHARE_TOKEN="你的 tushare token"
```

也可以复制 `.env.example` 自行管理本机环境变量，但不要把真实 token 提交到 Git。

## 常用命令

进入策略目录：

```bash
cd a-share-sepa-strategy
```

生成 A 股/港股通正式样表：

```bash
python build_tushare_sepa_dataset.py
```

生成交易前 Top10 复核：

```bash
python run_trade_gate_top10.py
```

收盘后跑全 A 筛选：

```bash
python run_full_a_sepa_screen.py
```

## 输出文件

脚本会在 `a-share-sepa-strategy/` 目录下生成：

- `Tushare_A股_港股通_SEPA正式样表.xlsx`
- `SEPA交易前闸门_Top10复核.xlsx`
- `全A_SEPA候选_每日筛选.xlsx`

## 使用原则

- 先股票池，后 Stage2，再交易计划。
- 只做多头趋势和强势突破，不做下跌反抽。
- 没有入场价、止损价、计划仓位，不给最终下单 GO。
- 单票亏损达到或超过 10%，按纪律清仓。
- 单票从持仓后最高点回撤进入 15%-20%，按纪律清仓或至少不再加仓。
- 单票计划后持仓市值不得超过总账户净值 15%。

本包不包含你的本机 token、虚拟环境、缓存、知识星球配置或日报工作流。
