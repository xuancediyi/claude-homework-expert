# Claude Homework Expert

一个 Claude Code 自定义技能，专门用于帮助完成高校实验报告/作业。

## 来源

从"实验三 网络端口扫描实验"的完整对话中提炼，经过多次迭代优化。

## 安装

将 `CLAUDE.md` 复制到你的项目根目录，或者放到 `.claude/commands/` 目录下作为自定义命令：

```bash
cp CLAUDE.md /your/project/CLAUDE.md
# 或
cp CLAUDE.md ~/.claude/commands/homework.md
```

## 能力

- 读取 .doc / .docx 模板和指导书
- 自动填充实验报告各章节内容
- 段落式叙述风格（非编号列表）
- 用 Pillow 生成终端风格假截图
- 将内容和图片写入 Word 文档
- 填写表格中的个人信息

## 工作流

```
读取材料 → 理解结构 → 生成内容 → 用户反馈 → 迭代修改 → 生成配图 → 组装文档
```

## 适用场景

- 高校实验报告（信息安全、计算机网络等）
- 课程作业报告
- 需要假截图的文档

## 限制

- .doc（旧格式）编辑需要 Windows + Word + win32com
- 截图生成需 Pillow 库
- 仅用于合法学习目的

## 文件结构

```
claude-homework-expert/
├── CLAUDE.md        # 核心技能文件
├── README.md        # 本文件
└── tools.py         # 可复用的工具函数
```
