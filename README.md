# 企业合规资质与到期预警核查（`qualification-skill`）

面向招投标审核、合规管理与政策申报团队，梳理企业全量证书资产、高新技术企业认定、行业准入许可与排污许可证，自动识别已过期与 90 天内临期证书，支持集团母子公司持证分列核查，输出交互网页看板、A4 PDF 报告、Excel 到期预警台账、文字速报与 `data.json`。

## 一句话安装

```bash
pip install -r qualification-skill/requirements.txt

# （可选）配置远端资质 MCP 服务地址与令牌；未配置时自动连接本地 handaas-mcp-server
export QUALIFICATION_MCP_URL="https://mcp.handaas.com/qualification/qualification_bigdata"
export QUALIFICATION_MCP_TOKEN="<你的专属令牌>"
```

> **令牌安全提示**：专属 `QUALIFICATION_MCP_TOKEN` 由你妥善保管，仅通过受控环境变量或客户端密钥设置注入，请勿写入 URL、代码仓库、日志或对话记录中，如发生泄露请立即轮换。

## 使用方法

### 1. 离线样例快速验证

```bash
python3 qualification-skill/scripts/collect_data.py \
  --enterprise "示例建筑工程有限公司" --dry-run \
  --output-dir qualification-skill/output/v2/dry_demo --build
```

### 2. 企业资质与到期预警分析

```bash
python3 qualification-skill/scripts/collect_data.py \
  --enterprise "中国建筑第八工程局有限公司" \
  --output-dir qualification-skill/output/v2/qual_case \
  --build --pdf
```

### 3. 集团母子公司持证分列核查

```bash
python3 qualification-skill/scripts/collect_data.py \
  --enterprise "小米科技有限责任公司" --include-subsidiaries \
  --output-dir qualification-skill/output/v2/qual_xiaomi_subs \
  --build --pdf
```

### 4. 交付质量检查

```bash
python3 qualification-skill/scripts/verify_gate.py --dir qualification-skill/output/v2/qual_case
```
