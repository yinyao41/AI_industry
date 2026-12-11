# AI_industry · AI 产业落地匹配 Demo V1.0

基于 **Streamlit + 阿里云百炼（通义千问）** 的产业落地双向匹配工具：

| 模式 | 输入 | 智能体 | 输出 |
|---|---|---|---|
| 企业找园区 | 1 家企业 + 多个候选园区 | 智能体1：企业选址匹配（`prompts/enterprise_to_parks.md`） | 园区综合排名、评分对比、雷达图、落地建议 |
| 园区找企业 | 1 个园区 + 多个候选企业 | 智能体2：园区招商匹配（`prompts/park_to_enterprises.md`） | 企业综合排名、招商难度、潜在贡献、招商建议 |

## 目录结构

```
AI_industry/
├── app.py                         # Streamlit 主程序（UI + 千问调用 + 评分计算 + 结果展示）
├── requirements.txt               # 依赖
├── prompts/
│   ├── enterprise_to_parks.md     # 智能体1 系统提示词（企业选址）
│   └── park_to_enterprises.md     # 智能体2 系统提示词（园区招商）
├── data/
│   ├── demo_enterprise_to_parks.json   # 演示数据（虚构，无需 API Key 即可查看结果页）
│   └── demo_park_to_enterprises.json
├── .streamlit/
│   ├── config.toml                # 主题、上传大小
│   └── secrets.toml.example       # Secrets 模板（真实 Key 不要提交）
└── README.md
```

## 页面输入项（共 5 项）

| 输入项 | 控件 | 必填 | 对应字段 |
|---|---|---|---|
| 目标企业／园区名称 | 单行文本框 | 是 | `target_name` |
| 目标企业／园区资料（企业BP / 园区资料） | 多文件上传 | 是 | `target_files` |
| 候选园区／企业名称列表 | 多行文本框（换行、逗号、顿号、分号均可，自动去重） | 是 | `candidate_names` |
| 候选园区／企业全部资料（园区资料 / 企业BP） | 多文件上传（自动识别归属，可下拉人工修正） | 是 | `candidate_files` |
| 补充匹配要求 | 多行文本框 | 否 | `additional_requirements` |

## 分工设计

- **程序完成**：名称解析去重、PDF/Word/PPT/Excel 正文提取、附件归属初判、综合加权评分、评分区间、信息覆盖率、匹配等级、排序。
- **结果导出**：一键下载 Word 分析报告（.docx），含排名、评分对比、详细分析及结论。
- **千问完成**：附件归属复核、公开信息检索（`enable_search`）、画像构建、各维度 0–100 评分及依据、推荐理由与建议。

---

## 部署流程：GitHub → Streamlit Community Cloud → 配置千问 API Key

### 1. 获取通义千问 API Key
1. 登录阿里云百炼控制台 <https://bailian.console.aliyun.com/>，开通模型服务。
2. 进入「API-KEY」管理页，创建并复制以 `sk-` 开头的 Key。

### 2. GitHub 仓库
代码已在 `https://github.com/yinyao41/AI_industry`。修改后在 GitHub 网页直接编辑提交，或本地 `git push`，Streamlit 会自动重新部署。

### 3. 在 Streamlit 部署
1. 打开 <https://share.streamlit.io/>，用 GitHub 账号登录。
2. 点击 **Create app** →「Deploy a public app from GitHub」。
3. 填写：Repository `yinyao41/AI_industry`，Branch `main`，Main file path `app.py`；可自定义 App URL。
4. 点击 **Advanced settings**，在 **Secrets** 中粘贴（也可部署后再配置）：
   ```toml
   DASHSCOPE_API_KEY = "sk-你的Key"
   DASHSCOPE_MODEL = "qwen-plus"
   ```
5. 点击 **Deploy**，等待依赖安装完成。

### 4. 部署后修改 Key（App settings）
应用页面右下角 **Manage app** →（或 share.streamlit.io 应用列表右侧 ⋮）→ **Settings** → **Secrets**，编辑后 **Save**，应用会自动重启生效。

> 国际站账号请额外添加 `DASHSCOPE_BASE_URL = "https://dashscope-intl.aliyuncs.com/compatible-mode/v1"`。

### 5. 本地运行（可选）
```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # 填入真实 Key
streamlit run app.py
```

## 注意事项
- 演示数据中的企业、园区均为虚构，仅用于预览结果页面。
- 千问 OpenAI 兼容接口不返回联网搜索的原始来源，结果中的链接需人工核实。
- 60% 信息覆盖率门槛、未知维度按 50 分暂计等规则为初始设定，可在测试后调整。
- 输出仅供决策参考，不构成投资或选址的最终意见。
