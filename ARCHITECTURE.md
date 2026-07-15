# ARCHITECTURE.md

## Current Structure

当前项目很轻量，主要由三个文件组成：

```text
Legal-Deid-Tool/
  README.md
  desensitizer.py
  ui.html
```

当前问题是：后端识别逻辑、文件处理、HTTP 接口、全局状态都集中在 `desensitizer.py`；前端结构、样式、交互脚本都集中在 `ui.html`。这让原型能快速跑起来，但不适合继续叠加功能。

## Recommended Structure

后续建议逐步演进为：

```text
Legal-Deid-Tool/
  README.md
  AGENTS.md
  TASKS.md
  ARCHITECTURE.md
  CODE_REVIEW.md
  desensitizer.py              # 临时入口，后续只负责启动
  ui.html                      # 临时前端入口，后续可拆分
  src/
    app.py                     # 本地 HTTP 服务入口
    config/
      default_rules.py         # 默认规则、标签、分组
    engine/
      detection_engine.py      # 敏感信息识别
      alias_groups.py          # 全称、简称、代词关联
      definition_extractor.py  # “以下简称”等定义提取
      suffix_scanner.py        # 公司后缀强匹配
    files/
      scanner.py               # 读取 docx/xlsx/pdf 文本
      processor.py             # 生成脱敏副本
    web/
      state.py                 # 本地服务状态
      handlers.py              # API 路由处理
    types/
      models.py                # 共享数据结构
  web/
    index.html
    styles.css
    app.js
  tests/
    samples/
    test_rules.py
    test_alias_groups.py
```

## Layer Responsibilities

### Page / Web Layer

负责用户看到和操作的部分，包括路径输入、扫描按钮、候选列表、人工确认、导出结果。它不应该直接写复杂识别规则。

### API Layer

负责接收前端请求，例如设置路径、预扫描、全文扫描、确认关联、执行导出。它应该调用业务逻辑，不应该自己写大量正则或文件处理细节。

### Data / Config Layer

负责保存默认规则、标签、分组、示例说明。以后如果要做“IPO 模板”“诉讼模板”“劳动争议模板”，也应该放在这里。

### Business Logic Layer

负责真正判断“什么是敏感信息”，包括正则匹配、公司简称、代词关联、一致替换、过滤误报等。

### File Layer

负责读取和写入 `.docx`、`.xlsx`、`.pdf`，保证原文件不被覆盖，并记录处理报告。

### Types Layer

负责定义结果结构，例如候选敏感信息、实体组、处理报告、错误信息。这样前后端和测试更容易对齐。

## Future Extension Path

建议按低风险顺序推进：

1. 先补测试样例和人工验证清单。
2. 再拆后端规则配置和识别引擎。
3. 再简化启动方式。
4. 再重做前端主流程。
5. 最后考虑本地模型增强。

## What Should Not Be Mixed Together

- 不要把 UI 文案和识别正则混在一起。
- 不要把文件读写和 HTTP 路由混在一起。
- 不要让页面脚本决定脱敏业务规则。
- 不要让识别引擎直接操作用户文件。
- 不要在没有验证样例的情况下大改规则。

## Future Items

以下能力可以讨论，但不属于当前阶段：

- 数据库
- 登录
- 支付
- PDF 导出报告
- 管理员编辑规则
- 使用统计和分析
- 云端模型
