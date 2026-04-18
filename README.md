# 📄 AI 简历智能筛选仪表盘

> 基于 Flask + 智谱 AI 大模型的批量简历解析与智能打分工具，支持多岗位动态适配。

![Python](https://img.shields.io/badge/Python-3.13-blue?logo=python)
![Flask](https://img.shields.io/badge/Flask-3.1-lightgrey?logo=flask)
![AI](https://img.shields.io/badge/AI-智谱GLM--4--Flash-purple)
![License](https://img.shields.io/badge/license-MIT-green)

---

## ✨ 项目简介

这是一个面向 HR 和技术面试官的 **AI 简历批量筛选工具**。

用户可一次上传多份 PDF/Word 简历，选择目标岗位（Python/Java/数据分析），系统将调用大模型进行**语义理解**，自动输出每份简历的匹配分数、核心技术栈和面试建议，并以可视化表格呈现。

### 核心价值
- 🤖 **AI 语义评估**：替代传统关键词匹配，真正读懂简历内容
- 📊 **批量处理与对比**：支持多文件上传、排序、最低分筛选
- 🎯 **岗位动态适配**：根据所选岗位自动调整评分标准
- 🧩 **健壮的错误处理**：对扫描件、格式错误给出明确提示

---

## 🛠️ 技术栈

| 分类 | 技术选型 |
|:-----|:---------|
| 后端框架 | Flask |
| AI 大模型 | 智谱 AI（GLM-4-Flash） |
| 文件解析 | pdfplumber（PDF）、python-docx（Word）、pywin32（.doc） |
| 前端界面 | 原生 HTML5 / CSS3 / JavaScript（毛玻璃渐变设计） |
| 版本管理 | Git / GitHub |

---

## 🎯 核心功能

- ✅ **批量上传与拖拽**：支持一次多选文件，也可直接拖拽至上传区域
- ✅ **多岗位适配**：下拉选择 Python/Java/数据分析岗位，AI 评分标准动态适配
- ✅ **智能语义打分**：大模型深度解析简历内容，输出 0-100 精准分数+定制面试建议
- ✅ **降级兜底保护**：AI 调用异常时，自动切换关键词权重打分，保障服务稳定可用
- ✅ **扫描件友好提示**：图片类扫描PDF、无法提取文本的文件，给出清晰错误说明
- ✅ **可视化结果表格**：清晰展示文件名、匹配分数、核心技术栈、面试建议
- ✅ **排序与筛选**：支持分数升降序排列、自定义最低分数线快速过滤简历

---

## 📸 功能演示

### 批量上传 & AI 智能打分结果
![运行截图](demo_batch.png)

> 上图展示两份简历上传后的AI对比结果：
> - AI 应用工程师简历：综合得分 95 分
> - 仅含基础Office技能简历：AI精准判定匹配度，得分 0 分



## 🚀 快速开始部署


### 1. 仓库克隆
```bash
git clone https://github.com/yi2224/resume-parser-ai.git
cd resume-parser-ai

### 2. 配置AI密钥

在项目根目录新建`config.py`文件，写入以下配置：

```Python

# 智谱AI接口配置
api_key = "你的智谱AI API Key"
base_url = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
```

### 3. 安装项目依赖

```Bash

pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
```

### 4. 启动项目服务

```Bash

python app.py
```

### 5. 访问使用系统

打开浏览器，输入以下地址即可进入系统：

```Plain Text

http://127.0.0.1:5000
```

## 📁 项目目录结构

```Plain Text

resume-parser-ai/
├── app.py                # Flask后端主程序，接口与业务逻辑入口
├── config.py             # 智谱AI API密钥配置文件
├── requirements.txt      # 项目依赖包清单
├── .gitignore            # Git忽略上传文件配置
├── demo_batch.png        # 批量打分功能演示截图
└── README.md             # 项目完整说明文档
```

## 📈 版本迭代历程

|版本|更新时间|核心迭代内容|
|---|---|---|
|v1.0|实现基础单文件上传、关键词权重打分、简易前端界面|
|v2.0|升级批量上传与拖拽功能，优化前端为毛玻璃UI，支持多文件并行处理|
|v3.0|接入智谱GLM大模型，实现语义智能评分，新增岗位选择适配功能|
|v3.1|修复中文文件名格式误判BUG，新增扫描件、空文本友好提示|
|v3.2|优化大模型Prompt，解决无关简历高分问题，评分更贴合岗位需求|
## ⚠️ 使用注意事项

1. **PDF文件限制**：仅支持可复制文字的原生PDF，图片型扫描PDF无法提取文字，会提示异常

2. **Word文件兼容**：.docx格式可直接解析，.doc旧版文件需安装Microsoft Word，建议优先使用docx

3. **API额度说明**：智谱AI新用户可领取免费调用额度，高频测试需控制请求频率

4. **兜底模式**：AI接口调用失败时，系统自动切换为关键词打分模式，保证服务不中断

## 🤝 贡献指南

欢迎各位开发者提交Issue反馈问题，也可发起Pull Request参与项目优化，共同完善功能、提升系统稳定性。

## 📄 开源许可证

本项目采用 **MIT License** 开源协议，可自由学习、修改和使用，禁止未经授权用于商业用途。

## 💬 结语

本项目持续维护迭代中。如果项目对你有帮助，欢迎点个⭐Star支持，也可分享给有需要的小伙伴！
> （注：文档部分内容可能由 AI 生成）