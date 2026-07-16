# 贡献指南

感谢你对 CJK PPTX Engine 感兴趣！🎉

这个项目刚开始，还有很多可以完善的地方。无论你是发现 bug、想加功能、还是改进文档，都欢迎。

## 你能贡献的方向

### 🐛 报告问题
- 用你的字体/PPT 跑审计，发现精度不对 → 提 [Issue](https://github.com/Poy-Coder/cjk-pptx-engine/issues)
- 附上：字体名称、字号、文本内容、引擎输出和 PowerPoint 实际截图的对比

### 🧪 字体校准
- 在本机跑 `cjk-measure registry` 看哪些字体被替换了
- 如果某个常用字体没被覆盖，提 Issue 告知字体名称
- 最好能附上字体文件路径（如 `C:/Windows/Fonts/xxx.ttf`）

### 📝 完善文档
- 英文翻译（项目文档目前以中文为主）
- 更好的使用示例
- 接入更多 PPT 生成工具的教程

### 💻 代码贡献
一些值得做但还没做的方向：

| 方向 | 难度 | 说明 |
|------|:----:|------|
| macOS/Linux 字体路径验证 | 低 | 确认字体搜索目录能覆盖主流系统 |
| 表格单元格文字测量 | 中 | 目前只测 shape 文本框，Table 里的文字没覆盖 |
| 性能优化（并行审计） | 中 | 大 deck（64页+）审计可以并行加速 |
| MCP Server | 中 | 暴露成 MCP 工具，让 Claude 等 AI 直接调 |
| 重叠检测的表格智能过滤 | 低 | 目前会把表格内的单元格重叠也报出来 |
| `font-size` 在段落级 vs run 级的探测 | 低 | 审计时优先读段落级字号 |

## 提 PR 流程

1. Fork 这个仓库
2. 创建你的特性分支：`git checkout -b feat/my-feature`
3. 改代码 + 加测试
4. `git commit` → `git push` → 提 Pull Request
5. 等待 Review

## 代码风格

- Python 3.9+，类型注解可选但推荐
- 核心逻辑不要引入额外依赖（测量引擎只依赖 Pillow + python-pptx）
- 函数要有 docstring，说明"为什么"而不是"是什么"

## 问题反馈

有任何想法，直接提 [Issue](https://github.com/Poy-Coder/cjk-pptx-engine/issues) 就行。不用担心问题太小或太大 🦊
