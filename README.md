# 📊 课程评估系统

AI 生成内容质量评估平台 - 用于对比评估多个 AI 模型生成的课程内容质量。

## ✨ 功能特性

- **多课程管理**：支持管理 21 门课程的评估数据
- **多主题评估**：每门课程包含 8 个评估主题
- **AI 模型对比**：对比 6 种 AI 模型（千问、文心、Claude、Gemini、Llama、GPT）的生成内容
- **多用户支持**：支持多个评估人员独立进行评估
- **本地存储**：所有数据存储在浏览器本地，保护隐私
- **Excel 导入/导出**：支持批量导入测试数据和导出评估结果

## 🚀 快速开始

### 在线访问

直接访问：[https://YOUR_USERNAME.github.io/course-evaluation-system/](https://YOUR_USERNAME.github.io/course-evaluation-system/)

### 本地运行

1. 克隆仓库
```bash
git clone https://github.com/YOUR_USERNAME/course-evaluation-system.git
cd course-evaluation-system
```

2. 使用 Python 启动本地服务器
```bash
python3 -m http.server 8080
```

3. 打开浏览器访问 `http://localhost:8080`

## 📖 使用说明

### 页面导航

- **主页** (`index.html`)：系统入口和功能介绍
- **评估详情页** (`evaluation-detail.html`)：主要工作区，进行评估操作
- **评估结果页** (`evaluation-result.html`)：查看和汇总评估结果

### 评估流程

1. **选择课程**：在顶部导航栏选择要评估的课程（1-21）
2. **选择主题**：在中间导航栏选择评估主题（8个主题）
3. **查看内容**：切换不同的 AI 模型标签，查看生成内容
4. **进行评估**：选择最佳版本并填写评语
5. **保存评估**：点击"保存并评估下一个主题"
6. **导出结果**：完成所有评估后，导出 Excel 报告

### 数据导入

支持导入包含以下数据的 Excel 文件：
- 课程信息（标题、老师、逐字稿）
- AI 模型生成的内容
- 主题配置

示例文件：`测试数据_2课程.html`

## 🛠️ 技术栈

- **纯前端**：HTML5 + CSS3 + JavaScript
- **数据存储**：LocalStorage
- **Excel 处理**：SheetJS (xlsx)
- **无需后端**：完全静态，可部署到任何静态托管平台

## 📁 文件结构

```
course-evaluation-system/
├── index.html              # 主页
├── evaluation-detail.html  # 评估详情页
├── evaluation-result.html  # 结果展示页
├── styles.css              # 评估页样式
├── result-styles.css       # 结果页样式
├── script.js               # 核心逻辑
├── 测试数据_2课程.html     # 测试数据示例
├── 本地存储功能说明.md     # 存储机制说明
└── README.md               # 项目说明
```

## ⚠️ 注意事项

- 数据存储在浏览器 LocalStorage 中，清除浏览器数据会丢失评估记录
- 不同浏览器的数据互不共享
- 建议定期导出 Excel 备份评估数据
- 首次使用建议导入测试数据熟悉系统

## 📝 更新日志

### v1.0.0 (2025-11-22)
- ✨ 初始版本发布
- ✨ 支持多课程、多主题评估
- ✨ 集成 6 种 AI 模型对比
- ✨ Excel 导入/导出功能
- ✨ 本地数据持久化

## 📄 许可证

MIT License

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！

---

Made with ❤️ for AI Content Quality Evaluation
