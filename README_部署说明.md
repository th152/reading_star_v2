# 阅读之星评分器 · AI同学优化版

## 已完成的核心调整

1. AI同学模型已改为：DeepSeek、豆包、智谱。
2. 模型ID已预置：
   - DeepSeek：`ep-20260604052500-vhmdg`
   - 豆包：`ep-20260603184540-xpsh5`
   - 智谱：`ep-20260603184742-pdwmt`
3. 代码中不再保存 API Key。部署时请在 Streamlit App 的 Secrets 中添加：

```toml
ARK_API_KEY = "你的火山引擎 Ark API Key"
```

如需给三个模型分别使用不同 Key，也可以设置：

```toml
DEEPSEEK_API_KEY = "..."
DOUBAO_API_KEY = "..."
ZHIPU_API_KEY = "..."
```

4. AI同学提示词已加强，要求模型返回 `indicators[].letter`，并规定公式必须使用同一组字母。
5. 代码增加了后处理校验：即使模型输出的公式字母不匹配，也会按指标顺序自动重建公式，例如 `Score = 0.3×A + 0.25×B + 0.2×C`。
6. 默认本地 D 盘路径已清空，部署到网上后建议通过页面上传 Excel/CSV。

## 部署

将本文件夹上传到 GitHub 仓库，然后在 Streamlit Community Cloud 中选择入口文件：

```text
streamlit_app.py
```

然后在 App 的 Secrets 中粘贴你的 API Key 配置即可。

## 本地运行

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## 本次可视化优化

- 排行榜可视化默认显示 Top 15 的每一位同学，不再只显示 1、3、5、7、9 等部分名次。
- 通过固定 Y 轴 tick 标签、动态图表高度、优化默认字号和左侧边距，保证直接打开页面即可完整看到每个名次的同学。
