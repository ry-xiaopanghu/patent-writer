# patent-writer

> 一个 [Claude Code](https://docs.claude.com/en/docs/claude-code/overview) skill，把"我有一个 idea"自动跑成专利工程师可直接接收的 `.docx` 中国发明专利**技术交底书**。

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

## 这是什么？

输入一段你脑子里的 idea（或一个代码目录），自动跑完 7 步流程，输出一份可直接交给专利工程师的 `.docx` 技术交底书 + 公司提案系统填写参考。

适用于 AI/算法/软件/通信/控制等多种技术方向（计算机视觉、信号处理、控制算法、边缘计算……）。

## 功能亮点

- **7 步工作流**（idea → 三要素 → 检索 → 可专利性判断 → 大纲 → 各章节 → 打分 → 生成 docx），每步中间产物落 JSON，可断点续跑、可团队接力
- **强 JSON Schema 三要素 + 全文术语锁定**，根治"独权写'拦截器'、实施方式写'代理层'"的术语漂移（专利工程师退稿最高频原因之一）
- **实施方式 4 步扩写法**（初稿 → 段落扩展 → 多实施例 → 技术深化），保证内容深度，不靠空话凑字数
- **权利要求两段式 + 4 类独权**（方法 / 系统 / 计算机可读存储介质 / 电子设备）+ Few-Shot 正例
- **技术效果"声明 → 关联特征 → 对比现有技术"三段式因果论证**，直击审查员驳回创造性时最常说的"未指明效果与技术特征的对应关系"
- **流程图自动渲染**：mermaid.ink 在线 API + kroki.io 双重回退，零本地依赖
- **Step 6 自动打分**（含术语一致性 5 分维度），<80 分自动回退重写最多 3 轮

## 快速开始

```bash
git clone https://github.com/<your-username>/patent-writer ~/code/patent-writer
bash ~/code/patent-writer/install.sh
```

详细说明见 [USAGE.md](./USAGE.md)。

安装好后，在 Claude Code 中直接说"写专利"、"帮我申请专利"或"这个能不能申请专利"即可触发。

## 文件结构

```
patent-writer/
├── README.md                # 仓库首页（你正在看）
├── USAGE.md                 # 使用指南
├── SKILL.md                 # skill 主文件，被 Claude Code 加载
├── install.sh               # 一键安装脚本
├── LICENSE                  # MIT
├── .gitignore
└── scripts/
    └── generate_docx.py     # 把 content JSON 渲染成 .docx
```

## 配置项

首次使用前需要：

1. 注册并配置两个免费检索 token（论文 + 专利），写入 `~/.config/patent-writer/secrets.env`
2. （可选）告诉 Claude 你团队已有专利清单的读取方式（任意形式：本地文件、内部 wiki、Notion 等）
3. （可选）告诉 Claude 贵公司专利提案系统的字段名

详见 [USAGE.md](./USAGE.md)。

## 贡献

- 改进规则 / 添加领域模板 / 优化 prompt：欢迎 PR
- Bug：欢迎 Issue
- 改进方向建议：欢迎在 Issue / Discussion 区讨论

## License

[MIT](./LICENSE)

## 免责声明

本 README 与 SKILL.md / USAGE.md 中所有 idea / 发明名称 / 技术方案 / 技术效果示例均为虚构，仅用于演示 skill 的工作流，不构成任何真实技术方案的公开。请勿将示例内容关联到任何具体公司、团队或产品。

## 致谢

借鉴自以下开源项目的若干设计点：
- [ninehills/PatentWriterAgent](https://github.com/ninehills/PatentWriterAgent) — Lead Agent + 多 subagent 架构、4 步扩写法、权利要求 Few-Shot
- [abelxiaoxing/PatentAgent](https://github.com/abelxiaoxing/PatentAgent) — 强 JSON Schema、Mermaid 禁忌清单、技术效果三段式因果论证
