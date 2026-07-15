[![Local Execution](https://img.shields.io/badge/Data-Local_Only-success.svg)](#)
[![Compliance](https://img.shields.io/badge/Compliance-PIPL%20%2F%20GDPR-blue.svg)](#)
[![UI](https://img.shields.io/badge/UI-Web_Interface-orange.svg)](#)

# 🛡️ Legal-Deid-Tool: 法律文档本地化脱敏工具

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Python: 3.12](https://img.shields.io/badge/Python-3.12-blue.svg)](https://www.python.org/)

### ⚖️ 为什么开发这个工具？
在处理 **IPO、美元债 (US Dollar Bond) 以及跨境并购** 等高敏项目时，律师经常需要对底稿进行脱敏处理。目前的公有云 AI 工具虽然强大，但存在严重的**数据合规隐患**。

**本工具的核心原则是：隐私第一。** 所有识别与处理逻辑均在本地完成，数据不出机，完美符合 PIPL（个人信息保护法）及 GDPR 的合规要求。

---

### ✨ 核心功能
* **本地化识别**：基于 `spaCy` 中文模型，无需联网即可识别姓名、机构、地点及日期。
* **正则增强**：针对法律文档特有的“身份证号”、“美元/人民币金额”、“银行账号”等进行精准匹配。
* **自定义规则**：支持通过正则表达式捕获特定的“项目代号”或“内部编号”。
* **可视化操作**：提供友好的 Web UI 界面，支持“路径配置 -> 扫描预览 -> 确认导出”的完整工作流。
* **全文一致性**：自动生成映射表（Mapping Table），确保同一主体在全文中被替换为统一的代号（如：`[机构_1]`）。

---

### 🛠️ 待解决的难题 (Seeking Feedback!)
目前该工具处于 Alpha 阶段，作为一名法律背景的开发者，我遇到了以下技术瓶颈，**诚挚邀请 NLP 及 AI 专家提供优化建议：**

1.  **识别的“机械化”问题**：目前的 `zh_core_web_sm` 模型对复杂的公司全称识别率较低，容易将长机构名切碎。
2.  **指代消解 (Coreference Resolution)**：如何识别文中出现的“该公司”、“本行”、“甲方”在语义上指向的是哪一个具体的已脱敏实体？
3.  **Transformer 集成**：是否有更优的本地化部署方案（如 `zh_core_web_trf` 或 Ollama 接入），能在保证隐私的前提下大幅提升理解力？

---

### 🔍 脱敏效果对比 (Before & After)

| 📄 原始底稿 (Original) | 🛡️ 脱敏后输出 (De-identified) |
| :--- | :--- |
| **江南科技股份有限公司**拟与**Morgan Stanley**签订承销协议。 | **[机构_1]**拟与**[机构_2]**签订承销协议。 |
| 法定代表人**张三**的身份证号为 **110105199001018888**。 | 法定代表人**[姓名_1]**的身份证号为 **[身份证_1]**。 |
| 本次募集资金总额为 **USD 50,000,000**。 | 本次募集资金总额为 **[美元金额_1]**。 |

---

### 🚀 快速开始

1. **环境准备**:
   ```bash
   python -m venv spacy_env
   source spacy_env/bin/activate
   pip install spacy python-docx openpyxl PyMuPDF flask
   python -m spacy download zh_core_web_sm
