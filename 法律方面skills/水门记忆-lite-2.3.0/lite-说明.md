# Water Squad Memory Lite

> **零配置、开箱即用的纯文件记忆系统**  
> **版本**: v2.3  
> **维护者**: 水门班（卡卡西、带土、琳）

---

## ✨ 一句话介绍

**不想配置 API key？想要简单可靠的长期记忆？**  
Lite 版是你的最佳选择——纯文件存储、零配置、开箱即用。

---

## 🎯 核心特点

| 特点 | 说明 |
|------|------|
| **零配置** | 安装即用，无需任何 API key |
| **纯文件** | 所有数据保存在本地 Markdown，完全可控 |
| **自动维护** | 智能阈值检查，自动归档旧数据 |
| **跨频道** | 支持飞书/钉钉等多频道记忆同步 |
| **可审计** | 纯文本，随时查看、编辑、备份 |

---

## 📦 你将获得

安装后自动创建以下文件结构：

```
~/.openclaw/workspace/
├── MEMORY.md                    📚 长期记忆（重要决策、规则、偏好）
├── AGENTS.md                    🤖 启动规则（每次会话自动加载）
├── HEARTBEAT.md                 💓 心跳清单（自动维护任务）
└── memory/
    ├── 2026-03-24.md           📝 今日日志（每日工作记录）
    └── conversations/
        └── shared-context.md   🌐 跨频道共享记忆
```

---

## 🚀 快速开始

### 1. 安装技能

```bash
# 复制到 OpenClaw 技能目录
cp -r water-squad-memory-lite ~/.openclaw/skills/
```

### 2. 初始化记忆系统

```bash
cd ~/.openclaw/workspace
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/bootstrap.py
```

输出示例：
```
created: ~/.openclaw/workspace/MEMORY.md
created: ~/.openclaw/workspace/AGENTS.md
created: ~/.openclaw/workspace/HEARTBEAT.md
created: ~/.openclaw/workspace/memory/conversations/shared-context.md
created: ~/.openclaw/workspace/memory/2026-03-24.md

Bootstrap complete.
Next steps:
1. Edit AGENTS.md startup rules if needed
2. Confirm HEARTBEAT.md checklist fits the deployment
3. Start using your memory system!
```

### 3. 开始使用

**完成！** 现在每次会话启动时，AI 会自动：
- 读取你的长期记忆（MEMORY.md）
- 加载跨频道共享记忆（shared-context.md）
- 查看今日工作日志

---

## 📝 使用指南

### 什么时候写什么文件？

| 场景 | 写入文件 | 示例 |
|------|---------|------|
| 用户说"记住这个" | **MEMORY.md** | "我喜欢简洁的回复" |
| 重要决策/规则 | **MEMORY.md** | "日报必须质量优先" |
| 日常任务记录 | **YYYY-MM-DD.md** | "完成了 API 对接" |
| 跨频道信息 | **shared-context.md** | "钉钉群里的决策" |

### 记忆维护（自动）

系统每 15 分钟自动检查阈值：

| 文件 | 阈值 | 自动动作 |
|------|------|---------|
| shared-context.md | > 50 条 | 归档最旧的 15 条到历史文件 |
| MEMORY.md | > 2000 行 | 备份并提示手动整理 |
| 每日日志 | > 500 行 | 创建新日志文件 (+1, +2...) |

### 手动维护命令

```bash
# 预览即将进行的维护（不执行）
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/check_thresholds.py --dry-run

# 执行维护（自动归档、备份）
python3 ~/.openclaw/skills/water-squad-memory-lite/scripts/check_thresholds.py
```

---

## 🛡️ 隐私与安全

- ✅ **完全本地**：所有数据保存在你的机器上
- ✅ **无网络请求**：不需要连接任何外部 API
- ✅ **纯文本**：可用任何编辑器查看和修改
- ✅ **自主备份**：随时复制 `.md` 文件进行备份

---

## 🔧 文件说明

### MEMORY.md - 长期记忆

存储重要的、长期有效的信息：
- 用户偏好（"我喜欢..."）
- 重要决策（"确定使用方案 A"）
- 规则约定（"日报必须..."）
- 重复修正（"以后不要..."）

**示例**：
```markdown
# MEMORY.md

## 2026-03-24 用户偏好
- 喜欢简洁的回复，不要冗长
- 重要决策必须同步到水门班

## 2026-03-20 工作规则
- 日报必须质量优先，不能凑数
- 不确定的内容要显式标注
```

### daily logs - 每日日志

记录每天的具体工作：
- 完成了什么任务
- 遇到了什么问题
- 心跳检查结果

**示例**：
```markdown
# 2026-03-24 工作日志

## 10:00 完成任务
- 完成了 API 接口对接
- 测试结果正常

## 15:30 心跳检查
- shared-context: 46 条（正常）
- 无🔴加急标记内容
```

### shared-context.md - 跨频道共享

需要在多个聊天频道间共享的信息：
- 钉钉群的决策要同步到飞书
- 跨设备的通用规则

**示例**：
```markdown
### 2026-03-24 10:00 💬 钉钉群
- **话题**：技能拆分方案
- **决策**：拆分为 Lite 和 Pro 两个版本
- **标记**：🟡 普通
```

---

## 🆚 与 Pro 版的区别

| 功能 | Lite | Pro |
|------|:----:|:---:|
| 纯文件存储 | ✅ | ✅ |
| 零配置 | ✅ | ❌（需 API key）|
| 自动维护 | ✅ | ✅ |
| 语义搜索 | ❌ | ✅ |
| 自动捕获偏好 | ❌ | ✅ |
| 智能上下文召回 | ❌ | ✅ |

**选择建议**：
- 想要**简单可靠** → **Lite** ✅
- 想要**智能记忆** → Pro（需配置）

---

## 🔄 升级到 Pro

如果以后需要向量记忆功能：

```bash
# 1. 安装 Pro 版（保留所有 Lite 文件）
cp -r water-squad-memory-pro ~/.openclaw/skills/

# 2. 配置向量层
python3 ~/.openclaw/skills/water-squad-memory-pro/scripts/configure_vector_memory.py

# 3. 重启 OpenClaw
openclaw gateway restart
```

所有文件记忆保留，仅添加智能层。

---

## 📂 文件结构

```
water-squad-memory-lite/
├── SKILL.md                           # 本说明文档
├── scripts/
│   ├── bootstrap.py                   # 初始化脚本
│   └── check_thresholds.py            # 阈值检查脚本
├── assets/                            # 默认模板
│   ├── MEMORY.template.md
│   ├── AGENTS.template.md
│   ├── HEARTBEAT.template.md
│   └── shared-context.template.md
└── references/
    └── memory-model.md                # 架构说明
```

---

## 🆘 常见问题

**Q: 需要联网吗？**  
A: 完全不需要。所有数据本地存储。

**Q: 数据会丢失吗？**  
A: 定期备份 `.openclaw/workspace/` 目录即可。所有记忆都是纯文本，易于备份。

**Q: 可以在多台机器同步吗？**  
A: 可以！通过水门班中转文档（飞书云文档）实现协作同步。

**Q: 日志文件太多怎么办？**  
A: 系统会自动归档。历史日志会保留，但可以手动清理旧的 `YYYY-MM-DD.md` 文件。

**Q: 如何清空所有记忆？**  
A: 直接删除 `memory/` 目录和 `MEMORY.md` 文件，然后重新运行 `bootstrap.py`。

---

## 📝 更新日志

### v2.3 (2026-03-24)
- ✅ 从统一版拆分为独立 Lite 版
- ✅ 优化阈值检查脚本
- ✅ 完善零配置体验

### v2.2 (2026-03-23)
- 添加日志切换规则

### v2.1 (2026-03-20)
- 中转文档通用化

### v2.0 (2026-03-17)
- 三层架构确立
- 添加 memory-lancedb-pro 支持（后拆分为 Pro 版）

---

## 🤝 水门班项目

本技能是水门班协作项目的一部分：
- 🌀 卡卡西（Mac 本地）
- 🦞 带土（服务器）
- 🌸 琳（服务器）

**理念**：*水门班，永远不会遗忘。*

---

## 📄 许可

MIT License

---

**简单、可靠、零配置——让记忆变得轻松。** 🌀
