# 贡献指南

感谢愿意改进 `review-material-builder`。这是一个面向**可打印学习资料**的通用排版工具，欢迎提交通用能力的改进、文档修订或原创示例。

## 开发与验证

1. 使用 Python 3.10+（推荐 3.12）和 Windows 上的 Microsoft Edge。
2. 建议用虚拟环境安装依赖：`python -m venv .venv`，然后 `pip install -r requirements.txt`。
3. 运行 `python -m unittest discover -s tests -v`；如具备完整环境，再运行 `python tools/run.py` 与 `python tools/verify_reference.py`。
4. 提交前请清理 `build/` 下的本机构建缓存和 `__pycache__/`，只保留仓库既有基准产物。
5. 不要重算或改写 `reference/reference-output.pdf`；它是示例的基准文本，不是需随字体变化而更新的截图。

## 内容与版权红线

- **不要提交任何真实课程的课件、讲义、教材摘录、考试题、回忆题、学生信息或未获授权的整理内容。**
- 示例题目、数据和案例必须是原创、无版权争议的；如为虚构，请明确标注。
- 不鼓励上传真题回忆或侵权题库。发现此类内容，维护者可拒绝合并或移除。
- 不要将某个真实学校、教师或机构包装成官方授权或押题来源。

## 代码约定

- 保持仅依赖 `requirements.txt` 中的公开包与 Python 标准库。
- 不把个人用户名、本地绝对路径、API key、登录态或浏览器资料提交到仓库。
- 改动生成逻辑时，同步更新 README 的配置/源稿说明；改动示例内容时同步更新 `overview_rows`、测试计数和参考成品。
- 提交信息建议使用 `feat:`, `fix:`, `docs:`, `test:`, `chore:` 等前缀。

## 报告问题

请提供：复现步骤、期望结果、实际结果、PDF 的哪一页或终端错误、系统与依赖版本。请先去掉私密内容。

提交贡献即表示同意以 MIT License 授权你的代码和文档。
