# patent-writer 使用指南

> 一个 Claude Code skill，用来撰写中国发明专利**技术交底书**，输出 `.docx` 给专利工程师。

---

## 1. 一分钟概览

- **输入**：你脑子里的 idea（一段话） + 可选的代码目录 / 内部 wiki 链接
- **输出**：`~/Desktop/zhuanli/<发明名称>/技术交底书-<发明名称>.docx` + `提案填写参考.txt`
- **耗时**：从 idea 到 docx 大约 15-30 分钟（取决于检索网络与回退次数）
- **触发方式**：在 Claude Code 中说"写专利"、"帮我申请专利"、"这个能不能申请专利"等

---

## 2. 安装（首次使用，5 分钟）

### 2.1 一键安装（推荐）

```bash
# 1) 克隆仓库
git clone https://github.com/<your-username>/patent-writer ~/code/patent-writer

# 2) 跑安装脚本
bash ~/code/patent-writer/install.sh
```

`install.sh` 会自动：
- 检查 Python 3 / pip / Claude Code 是否就绪
- 安装 `python-docx` 与 `deepxiv-sdk`
- 把 skill 软链接到 `~/.claude/skills/patent-writer`
- 引导你输入 token 写入 `~/.config/patent-writer/secrets.env`

### 2.2 手动安装（如果一键脚本失败）

```bash
# 1) 安装 Python 依赖
pip install python-docx deepxiv-sdk

# 2) 软链接到 Claude Code skills 目录
ln -sf ~/code/patent-writer ~/.claude/skills/patent-writer

# 3) 配置 token
mkdir -p ~/.config/patent-writer
cat > ~/.config/patent-writer/secrets.env <<EOF
DEEPXIV_TOKEN=你的_deepxiv_token
SERPAPI_KEY=你的_serpapi_key
EOF
chmod 600 ~/.config/patent-writer/secrets.env
```

### 2.3 验证安装

新开一个 Claude Code 会话，输入 "写专利"，如果 Claude 回复"我会按 7 步流程帮你撰写技术交底书…"，安装成功。

---

## 3. 申请 token（首次必做）

### 3.1 deepxiv token（论文检索，免费）

注册地址：https://data.rag.ac.cn/register

注册成功后在控制台获取 token，写入 `~/.config/patent-writer/secrets.env`：
```
DEEPXIV_TOKEN=<复制的 token>
```

### 3.2 SerpAPI key（专利检索，每月 250 次免费）

注册地址：https://serpapi.com/users/sign_up

- 免费版每月 250 次查询，按 4 组关键词每次专利平均消耗 4 次，**够撰写约 60 个专利**
- 升级付费版（$50/月，5000 次）按个人/团队需求
- 拿到 key 后写入：
  ```
  SERPAPI_KEY=<复制的 key>
  ```

---

## 4. 完整工作流（你提个 idea 后会发生什么）

```
1. Step 1   整理 idea               ────────  你提供，Claude 整理成结构化摘要给你确认
2. Step 2   三要素 JSON Schema       ────────  Claude 输出三要素 + 核心组件命名（重要：术语锁定）
3. Step 3   检索现有技术              ────────  论文 + 专利 + 团队已有专利去重（可选）
4. Step 3.5 修正三要素                ────────  根据检索结果细化
5. Step 3.8 可专利性判断              ────────  ✅可申请 / ⚠️风险较高 / ❌建议不申请
6. Step 4.0 发明名称 3 选 1           ────────  Claude 给候选你挑
7. Step 4.1 权利要求框架              ────────  两段式 + 4 类独权（方法/系统/介质/设备）
8. Step 5   并行写各章节 + 多张流程图  ────────  实施方式 4 步扩写法到 ≥6500 字
9. Step 6   审查打分（满分 100）      ────────  <80 自动回退重写，最多 3 轮
10.Step 7   生成 .docx + 提案填写参考  ────────  落到 ~/Desktop/zhuanli/<发明名称>/
```

中间所有产物落到 `~/Desktop/zhuanli/<发明名称>/.workspace/` 下的 JSON 文件，可断点续跑、可团队接力。

---

## 5. 三种典型用法

### 5.1 我有一段 idea
```
我做了一个数据分析 Agent，可以调用 text2sql、根因分析、SQL 查询等工具
生成数据分析报告。我想为报告中的关键数字加溯源能力，点击数字可以
跳转到工具的执行记录...
```
直接把这段话扔给 Claude，触发 skill 即可。

### 5.2 我没 idea，请基于代码目录建议
```
帮我看看 ~/code/your-project 里有什么可以申请专利的方向
```
Skill 会读关键文件，提供 3-5 个方向供选择。

### 5.3 我已有内部设计文档
```
帮我写专利，参考这个内部 wiki 文档：<URL>
```
Skill 会用合适的工具读取（如已配置内部 wiki CLI）。如果没有可读工具，把文档内容贴给 Claude 即可。

---

## 6. 常见问题

### Q1: 跑到一半中断了，能续跑吗？

可以。`~/Desktop/zhuanli/<发明名称>/.workspace/` 下保留了所有中间 JSON。新会话告诉 Claude "继续<发明名称>这个专利"，它会读取 workspace 文件接着跑。

### Q2: 检索 token 超额了怎么办？

- SerpAPI：免费 250 次/月不够时升级付费，或临时降级用商用专利数据库（PatSnap / 智慧芽 / Google Patents 网页版）手动检索后告诉 Claude 关键发现
- deepxiv：免费额度较多，一般够用

### Q3: Mermaid 流程图渲染失败？

`generate_docx.py` 默认走 `mermaid.ink` 在线 API（无需本地装 mmdc）。如果国内网络阻塞，会自动回退 `kroki.io`。两者都失败会把 Mermaid 源码贴到文档里让你手动渲染。

### Q4: docx 打开图片看不到？

99% 是 docx 还在被 Word/WPS 锁住。先关掉再重开。

### Q5: 我想加自己的章节模板/术语规则

直接修改 `~/.claude/skills/patent-writer/SKILL.md` 是临时改法。建议在 GitHub 提 PR 让所有人受益。

### Q6: Step 6 打分一直不到 80 分怎么办？

最多 3 轮自动回退重写后，Claude 会把扣分项告诉你，你可以选：
- 放弃（这个 idea 可能真不适合申请）
- 强行通过（你心里有数）
- 手动补充（你给关键技术细节，Claude 重写）

### Q7: 怎么贴合我们公司的提案系统？

不同公司的专利提案系统字段不同（提案名称 / 关键词 / 核心创新点 / 技术领域 / 发明人比例 / 产出地等）。把你公司的字段名告诉 Claude，它会按字段输出 `提案填写参考.txt`。

### Q8: 怎么读取我们团队已有的专利清单去重？

形式不限——本地 Markdown、内部 wiki、Notion、Google Doc 等都行。把读取方式告诉 Claude 即可，例如：
- `cat ~/path/to/team-patents.md`
- 用你公司内部 wiki CLI 读
- 把内容直接贴给 Claude

如果没有清单，跳过 Step 3C 即可。

---

## 7. 反馈与贡献

- 在 GitHub 仓库提 Issue / PR
- 法律 / 格式相关问题：建议咨询贵公司专利工程师，本工具仅辅助撰写，不替代专业法律建议

---

## 8. 致谢

本 skill 借鉴了开源项目 [PatentWriterAgent](https://github.com/ninehills/PatentWriterAgent)（Lead Agent + 多 subagent 架构、4 步扩写法、权利要求 Few-Shot）和 [PatentAgent](https://github.com/abelxiaoxing/PatentAgent)（强 JSON Schema、Mermaid 禁忌清单、技术效果三段式因果论证）的若干设计点。
