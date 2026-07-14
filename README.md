# BI Dashboard Pro

将亚马逊产品周报 Excel 转换为单文件 HTML BI 看板的本地桌面工具。项目来自真实运营场景，覆盖销售、利润、广告效率、库存、预算达成和策略抓手等指标，并兼容新旧两类周报模板。

## 核心能力

- 自动识别 Excel 新旧格式与列名别名
- 汇总销售额、同比、利润率、ACOS、TACOS、CTR、CVR 和库存指标
- 按产品与区域生成可排序的单文件 HTML 看板
- 提供 H0-H3 产品组合分类、问题识别和动作建议
- 支持预算达成、库存滞压、北极星指标、策略和抓手展示
- 本地运行，不上传原始业务表格

## 快速开始

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

浏览器访问 `http://127.0.0.1:5100`，上传 `.xlsx` 或 `.xls` 文件生成看板。

## 项目结构

```text
bi-dashboard-pro/
├── app.py                         # Flask 本地服务
├── launcher.py                    # Windows 桌面启动器
├── scripts/
│   └── extract_and_generate.py    # Excel 提取与单文件看板生成
├── templates/
├── static/
├── assets/
├── requirements.txt
└── 启动.bat
```

## 公开版脱敏说明

- 未提交任何 Excel、HTML 输出、历史记录、日志或安装运行时。
- 已移除源码中针对真实员工姓名的硬编码筛选，负责人从表格内容动态识别。
- 未包含账号、ASIN、店铺、客户数据、API Key、Webhook 或内部 URL。
- 服务仅绑定本机回环地址。

## License

MIT
