---
name: autolinker-usage
description: >-
  AutoLinker 易语言 AI Agent 支持库使用指南。涵盖安装配置、多协议流式 AI 对话与图片输入、
  五级权限策略与命令白名单、计划/目标模式、会话回退/分叉与 @/$ 上下文引用、
  回合级变更汇总与统一 Diff 审阅回滚、只读探索子代理（explore_codebase）、
  生命周期 Hooks（hooks.json）、分层 .AGENTS.md 规范与项目跨会话记忆（.MEMORY.md）、
  右键菜单、链接器切换、EC 模块管理、MCP 长连接会话池/BM25 延迟加载/Resources/Prompts/OAuth 2.0 与本地网关、
  外部 Agent 配置、多实例路由、原生窗口及事件编辑、EideCore 安装与编译。用于配置 AutoLinker、
  连接外部 Agent 到易语言 IDE、理解代码读取原理，以及按错误原文和 trace 排查
  快照、镜像、MCP、OAuth、Hooks、子代理、项目记忆、回合审阅回滚、源码写入、编译、备份恢复和版本兼容性问题。
---

# AutoLinker 使用指南

AutoLinker（`AutoLinker.fne`）是易语言支持库，在 IDE 启动时加载，提供 AI 辅助编码和本地 MCP 服务器，支持 Claude Code、Codex、Cursor、Windsurf 等外部 Agent 通过 IDE 读写 `.e` 工程。

`.e` 源码为加密单文件格式，无法在 IDE 外直接编辑。AutoLinker 从 IDE 内存导出临时快照（含未保存修改），由 e-packager 解包为文本镜像供读取和搜索；修改按镜像路径映射回 IDE 真实程序项，不直接改写磁盘 `.e` 文件。

**项目地址**：https://github.com/aiqinxuancai/AutoLinker  
**下载与更新**：https://github.com/aiqinxuancai/AutoLinker/releases  
**权威文档**：`README.md`、`CONFIG.md`、`AGENTS.md`

## 安装

1. 下载最新 Release，将 `AutoLinker.fne` 放入易语言 `lib` 目录，在 IDE 中启用该支持库。
2. 支持下限为易语言 **5.6 / x86**，主要开发环境为 5.95；按实际 ABI 布局和入口校验决定可用性，不按版本号放行未知版本。窗口事务实测覆盖 5.6、5.71、5.95 和增强补丁 v1.1；5.93→5.95 正版补丁仅完成 ABI 验证，运行验证受加密狗授权限制。
3. 不支持 Windows 7。
4. IDE 启动时自动启动 MCP 服务器，日志写入 IDE 输出窗口和 `AutoLinker\Log\autolinker_pid<PID>.log`。

已安装后通过”工具菜单 → AutoLinker 设置 → 关于 → 组件更新”检查和更新 AutoLinker 或 e-packager。更新 AutoLinker 需退出 IDE 后替换 `AutoLinker.fne`。

普通 IDE 启动时若 `tools/EideCore.exe` 缺失，后台尝试一次下载安装；失败可在关于页手动重试。已有 EideCore 不自动检查或更新，仅通过“手动更新”主动下载；无头编译启动不下载。也可将 AutoLinker Release 的 EideCore 包解压到易语言目录的 `tools`。组件显示实际编译 tag；发布复用旧附件时保留旧组件版本，SHA-256 只作完整性校验。

AutoLinker 运行目录为 `{易语言安装目录}\AutoLinker\`，配置、日志、会话、配色、SKILL 等目录和文件**由 AutoLinker 启动时自动创建**，无需手工准备。工程级文件（`.AGENTS.md`、`.MEMORY.md`、`.autolinker\hooks.json` / `{stem}.hooks.json`、工程 SKILL）位于 `.e` 文件旁，仅在使用时创建。

常用路径：

| 用途 | 路径 |
| --- | --- |
| 运行根目录 | `{易语言安装目录}\AutoLinker\` |
| AI 配置 | `{易语言安装目录}\AutoLinker\AIConfig.json` |
| 全局 Hooks | `{易语言安装目录}\AutoLinker\hooks.json` |
| 项目 Hooks 信任清单 | `{易语言安装目录}\AutoLinker\AIHookTrust.json` |
| 外部 MCP OAuth 令牌（DPAPI 加密） | `{易语言安装目录}\AutoLinker\AIMcpOAuthTokens.json` |
| 日志 | `{易语言安装目录}\AutoLinker\Log\` |
| 会话 | `{易语言安装目录}\AutoLinker\Session\` |
| 全局 SKILL | `{易语言安装目录}\AutoLinker\Skills\` |
| 其他配置 | `{易语言安装目录}\AutoLinker\Config\` |
| 临时缓存 | `%TEMP%\AutoLinker\Cache\` |
| 临时工作区镜像 | `%TEMP%\AutoLinker\workspace-mirror\` |

## 功能概览

### 1. AI Agent 对话页

直接告诉 AI 你的需求，它会自动搜索、读取、编辑当前工程并插入代码。OpenAI Chat、OpenAI Responses、Claude、Gemini 四套协议均已统一走流式 Agent Loop：
- **上下文引用补全**：输入 `@` 唤起当前工程页面/文件选择器，输入 `$` 唤起已装 SKILL 选择器（支持中文前缀触发、方向键/`Enter`/`Tab` 选中，如 `$pdf 分析这份文档`）。
- **三段式上下文治理与并行调度**：超长工具输出自动落盘到会话 `tool-output/` 并通过 `read_tool_output` 按 UTF-8 分页回读；结合老旧工具输出微裁剪、工具栏「压缩」手动压缩及 HTTP 400/413 溢出自动压缩；同批次只读工具自动并行执行，写入工具串行经过 IDE 主线程。
- **ConPTY 命令执行**：Windows 10/11 优先启用原生 ConPTY（失败时回退匿名管道），支持 `write_stdin` 交互、ANSI 转义清理、实时尾部输出预览与取消/切换会话时的进程回收。

#### 权限模式与命令白名单

源码写入与本机 Shell 执行完全解耦。在对话右下角模式菜单中切换五级权限预设：
- **手动（`ask`）**：默认模式，写入源码、编译变更与本机命令执行前均请求确认。
- **只读（`read_only`）**：仅允许只读检索与分析，禁止写入与命令执行。
- **自动允许源码修改（`auto_source_edits`）**：自动放行源码类写入，本机命令仍需审批。
- **命令白名单（`command_allowlist`）**：自动放行当前工程目录内匹配持久化前缀白名单的常规命令（可在审批卡片一键「始终允许 \<前缀\>」或在「AI 其他设置 → 常规与搜索 → 本机命令白名单」管理；高危破坏命令不可加入白名单）。
- **全自动（`full_auto`）**：自动放行源码修改与常规开发命令（含 PowerShell 变量、`Start-Process`、脚本与管道）；仅对高危破坏命令（如 `Remove-Item`/`del`/`taskkill`/`git reset --hard`/`iex`）提示原因并要求人工确认，对系统灾难级命令（如 `format`/`diskpart`/`shutdown`/`-EncodedCommand`）硬拦截。

#### 会话回退、分叉与搜索

- 历史会话浮层支持**全文搜索**（带命中预览）、**内联重命名**与多选批量删除。
- 每条用户消息支持按轮次**回退（Rewind）**与**分叉（Fork）**：回退时可选择同步回滚该轮发送前保存的 `.BAK` 工程快照；分叉会复制对应轮次的图片与落盘工具输出并开启独立新会话。

#### 只读探索型子代理（`explore_codebase`）

需要大范围调研工程源码或分析外部 `.ec` 模块时，主对话模型可调用内部工具 `explore_codebase` 委派只读子代理在隔离上下文中检索并返回精简结论，避免撑爆主上下文：
- **隔离边界**：双层只读白名单校验，默认允许只读源码/镜像工具（含串行 `e_packager` 解包外部 `.ec` 到镜像临时目录），严禁任何写工具、Shell、外部 MCP 或递归委派；不碰 IDE 写锁、不触发 Hooks。
- **配置与并发**：在「工具菜单 → AutoLinker 设置 → AI 其他设置 → 只读子代理」可启停、单独选择模型端点/端点分组（留空继承主模型）及设置最大轮数（2~20，默认 12）。进程内并发上限为 3，支持独立超时与父请求取消联动。
- **界面表现**：对话中实时插入可折叠的「只读子代理」卡片（运行中自动展开，结束后收起），展示模型名、探索轮数、只读工具清单与最终结论。

#### 生命周期 Hooks（`hooks.json`）

兼容 Codex / Claude `hooks.json` 子集，支持 `PreToolUse`、`PostToolUse` 与 `Stop` 三个生命周期阶段：
- **配置文件**：全局 `{易语言安装目录}\AutoLinker\hooks.json` + 项目级 `<工程目录>\.autolinker\hooks.json` / `<工程目录>\{文件名}.hooks.json`。
- **能力与安全**：`PreToolUse` 支持按正则 `matcher` 阻断（退出码 2 或 JSON `decision: "block"` / `continue: false`）或改写入参（`updatedInput`），改写后的参数仍会经过 Plan Mode 与权限策略校验；`PostToolUse` 用于执行后检查并注入反馈；`Stop` 作为完成前门禁（内置 `stop_hook_active` 防死循环上限）。
- **项目级信任机制**：项目目录中的 `hooks.json` 按规范化路径 + 内容 SHA-256 持久化到 `AIHookTrust.json`；首次发现或文件内容变化时必须经用户确认信任才执行。全局编辑与项目信任管理位于「工具菜单 → AutoLinker 设置 → AI 其他设置 → 生命周期 Hooks」。

#### 外部 MCP 完整协议、BM25 工具检索与 OAuth 2.0

在「工具菜单 → AutoLinker 设置 → MCP → AI 对话接入」中为内置 AI 挂载第三方 MCP 服务器时：
- **长连接会话池与工具过滤**：复用 stdio / Streamable HTTP 长连接和工具目录缓存懒启动，支持每服白名单（`allowed_tools`）/ 黑名单（`disabled_tools`）与图片结果透传。
- **客户端 BM25 延迟加载（`tool_search`）**：单服勾选「延迟加载工具」或总外部 MCP 工具数超过 20 个时，延迟工具不直接塞入初始上下文，模型按需调用 `tool_search`（支持中英文分词与 `"*"` 浏览）后，命中的工具 Schema 会在下一轮动态追加到全部 4 套协议的工具列表并在会话内保持激活。
- **Resources / Prompts 支持**：自动缓存 `initialize` 能力，提供内部只读工具 `list_mcp_resources`、`read_mcp_resource`、`list_mcp_prompts`、`get_mcp_prompt`。
- **OAuth 2.0 授权**：支持 RFC 9728 / RFC 8414 / OIDC 自动发现、RFC 7591 动态客户端注册（或静态 Client ID）、PKCE S256 与本地回环回调；在设置页点击「OAuth 登录」即可拉起浏览器授权，令牌以 Windows DPAPI 加密存储在 `AIMcpOAuthTokens.json`，并在遇到 HTTP 401 时自动刷新重试。

#### 回合级变更汇总与统一 Diff 审阅

每轮对话中只要有真实成功执行的工程写入（涵盖源码程序集/类/固定表、原生窗口 XML、图片/声音资源、`.ec` 模块与支持库，共 12 个写工具），对话末尾会自动生成**「本轮变更汇总」审阅卡片**：
- 同一文件在同一轮内的多次编辑自动合并为单条净变更统一 Diff，保留首次修改前的页级 `snapshot_id` 与本轮发送前的 `.BAK` 快照。
- 支持在卡片内即时切换文件 Diff、点击**标记已审阅**、对普通源码页点击**回滚此页**（调用 `restore_file_snapshot`），或点击**整轮回滚**通过 `.BAK` 快照原子恢复全工程并保留当前对话与安全快照。

#### 多模态图片输入

支持点击回形针按钮、粘贴剪贴板或拖放图片到输入区。每条消息最多 10 张，单个文件不超过 20 MB，过大图片会缩放到最长边 2048 像素、处理后不超过 4 MB。

使用前必须选择支持图像理解的多模态模型。在”工具菜单 → AutoLinker 设置 → 模型配置 → 图片输入”配置：
- **自动识别模型能力**（默认）：禁止已知纯文本模型，未识别模型按协议尝试发送
- **启用**：仅当确认模型支持图片但自动判断错误时使用
- **禁用**：模型或中转站不接受图片时使用

提示”当前模型配置已禁用图片输入”时，应切换到多模态模型，而非强制启用。

#### 计划模式

需要先调查工程、比较方案或审批高影响修改时，点击”计划”进入。

1. 计划模式下 AI 只能探索、读取、搜索和设计方案，不能写入/回滚源码、编译或执行命令。
2. 存在关键歧义时 AI 可显示结构化问题；回答问题不等于批准方案。
3. AI 提交方案后进入”待批准”，检查后选择批准或提供修改意见。
4. 退出计划模式会清除未批准的计划，不会自动实施修改。

适合需求不清、多文件、可能改变工程结构或需评审实现路径的任务；明确的小修改直接对话即可。

#### 目标模式

需要 AI 跨多轮持续推进长期任务时，在输入框写清目标并点击”目标”。目标会持久保存，AI 不会因一次回复就停止，而会在上一轮结束后继续推进；新消息会优先处理。

- 点击目标可打开管理菜单：暂停/恢复/标记完成/清除。创建新目标前需先清除已有目标。
- 只有确实全部完成时才标记完成；只有缺少必要输入或需等待外部状态变化时才标记阻塞。
- 记录累计 Token 和执行时间。暂停、阻塞或计划模式期间不累计时间。
- 计划模式与目标模式同时存在时，目标推进暂停，批准或退出计划后恢复。

适合长期实现、排错和迁移任务。简单查询或局部修改不要开启。

### 2. 右键 AI 菜单

- **AI优化函数**：保持行为一致的前提下优化当前函数
- **AI为当前函数添加注释**：生成函数注释
- **AI翻译当前函数+变量名**：改为英文 `lowerCamelCase`
- **AI翻译选中文本**：翻译选中文本
- **AI按当前页类型添加代码**：根据页面类型和上下文生成新代码

### 3. 工程规范与跨会话记忆（`.AGENTS.md` / `.MEMORY.md`）

- **分层规范（`AGENTS.md`）**：按「用户级（`%USERPROFILE%\.codex\AGENTS.md` / `.agents\AGENTS.md` / `AGENTS.md`）→ 项目目录层级 `AGENTS.md` → 当前源码同名 `{文件名}.AGENTS.md`」逐级加载并注入所有 AI 功能的系统提示词，相当于易语言的 `CLAUDE.md`。
- **项目跨会话记忆（`{文件名}.MEMORY.md`）**：位于 `.e`/`.ec` 同目录，用于记录工程架构、模块依赖、编译要点与已知坑点，自动注入聊天系统提示词稳定前缀（上限 16 KB UTF-8 安全截断；右键菜单等单次任务不注入）。
  - **双入口 + 强制审阅**：点击聊天工具栏「记忆」按钮手动提炼，或由 AI 调用内部工具 `propose_project_memory` 主动提议；两者均**绝不直接写盘**，而是生成可编辑的内联审阅卡片，经用户确认后才原子写入（UTF-8 BOM + CRLF）。
  - 开关位于「AI 其他设置 → 常规与搜索 → 启用项目跨会话记忆」。

也可通过“工具菜单 → AutoLinker 设置 → 提示词配置”中的标签页（`项目规范 (AGENTS.md)` | `项目记忆 (MEMORY.md)` | `系统提示词`）直接查看和编辑。

### 4. 按源码切换链接器

通过”工具菜单 → AutoLinker 设置 → 链接器自动切换”添加和编辑多个 `link.ini` 配置，在”主菜单 → 编译”中切换当前源码使用的链接器。

### 5. 调试/编译时自动切换动态和静态 ec

将同一模块的动态版和静态版 ec 文件放在**同一文件夹**。AutoLinker 会自动切换：”开始编译”用静态版，”开始调试”用动态版。常用于 VMP SDK、ExDui。通过”工具菜单 → AutoLinker 设置 → 模块自动切换”维护规则。需先引用其中任意一个 ec。

### 6. 项目级按配置编译

通过”工具菜单 → AutoLinker 设置 → 编译配置”为当前工程维护多个输出配置，从”主菜单 → 编译 → 按配置编译”选择。配置保存于 `<文件名>.autolinker.json`，支持 `auto`、窗口/控制台 EXE、DLL、ecom、静态编译和 PowerShell 前后置动作。提交后 AutoLinker 生成当前 IDE 内存工程快照，启动独立隐藏的 `e.exe` 异步编译。完整字段和排错见 `docs/project-build-menu-integration.md`。

### 7. 核心库 C++ 重写

使用现代 C++（`.lib`、32 位）替换核心库函数，提升性能、反破解、防御性免杀。通过”工具菜单 → AutoLinker 设置 → 核心库函数重写”配置强制链接的 `.lib` 列表（排在 `krnln_static.lib` 之前；可按链接器名称子串匹配；每条规则可单独启用）。启用 `/FORCE`；自有 Lib 需禁用 `/GL`。参考实现见 `TestCore`（C++20 / VC2022）。

### 8. 将当前 `.e` 解包到目录

上下文菜单”将[<file>.e]反编译到目录”通过 e-packager 反编译当前打开的 `.e`。仅打开 `.e` 源码时启用。

### 9. 鼠标后退键撤销上一次修改

跳转到上一个修改位置。

### 10. 统一设置窗口

入口为”工具菜单 → AutoLinker 设置”。回答”某功能在哪里”时，给出下表完整路径：

| 设置页签 | 位置和用途 |
| --- | --- |
| 模型配置 | 管理模型端点、端点分组、API Key、协议、思考等级与图片输入 |
| 提示词配置 | 管理当前工程的 `{文件名}.AGENTS.md` 项目规范、`{文件名}.MEMORY.md` 项目跨会话记忆与全局系统提示词 |
| AI 其他设置 | 分三页签管理：「常规与搜索」（源码编辑模式、编译方式、项目跨会话记忆开关、联网搜索平台与密钥）、「只读子代理」（启停、独立模型目标、最大轮数）、「生命周期 Hooks」（全局 `hooks.json` 编辑器、示例模板与项目级信任管理） |
| MCP | 管理本地 MCP 网关访问模式，以及内置 AI 接入的第三方 MCP（支持长连接会话池、懒启动、工具过滤、BM25 延迟加载、Resources/Prompts 与 OAuth 2.0 登录） |
| SKILL | 安装、启停、更新、打开目录或卸载全局/工程级技能 |
| 备份与恢复 | 管理 AI 对话、定时快照与工具写入三类 `.BAK` 备份及工程恢复 |
| AI 对话配色 | 选择内置配色，或新建、复制、重命名、删除和编辑自定义配色 |
| 链接器自动切换 | 管理 `link.ini` 配置；实际切换在“主菜单 → 编译” |
| 模块自动切换 | 维护调试/编译时动态、静态 ec 自动切换规则 |
| 核心库函数重写 | 维护需要强制链接的 `.lib` 规则 |
| 编译配置 | 维护项目级输出目标、静态编译和前后置动作；执行入口在“主菜单 → 编译 → 按配置编译” |
| IDE 增强 | 调整日志中心、编译内部日志 Hook、调试输出快速路径及通用型支持 |
| 关于 | 查看版本、项目链接；检查或更新 AutoLinker 与 e-packager，下载安装或手动更新 EideCore |

“AI 对话配色”提供默认和内置深色配色。内置配色不可直接修改，可先复制再编辑；自定义配色可调整 7 个主色，再按需展开高级颜色覆盖。右侧实时预览，保存后立即应用到 AI 对话界面。

工具菜单其他项：
- **打开项目目录**：打开当前 `.e` 文件所在目录
- **打开 AutoLinker 配置目录**：打开 `{易语言安装目录}\AutoLinker\`
- **打开易语言目录**：打开当前易语言 IDE 所在目录

## AI 服务商配置

完整说明见 `CONFIG.md`。在”工具菜单 → AutoLinker 设置 → AI 接口”配置。推荐流程：**使用预设站点新建** → 选择站点/模型 → 填写 API Key → 测试连通性 → 保存。

优先使用对易语言友好的高能力模型，如 `gpt-6.1-sol`、`deepseek-flash` 等；选型可参考[易语言大模型基准评分](https://e-language-bench.apptest.dev)。

| 配置项 | 使用说明 |
| --- | --- |
| 配置组 | 保存多套配置，可新建、重命名、删除或切换 |
| 接口协议 | 选择 `OpenAI Chat`、`OpenAI Responses`、`Gemini` 或 `Claude`，需与服务商匹配 |
| 接口地址 | 服务商 Base URL；优先使用预设自动填写 |
| API 密钥与模型 | 均必填；妥善保管密钥；可点击 `↻` 获取模型列表 |
| 上下文长度 | 达到 90% 自动压缩；留空使用默认值 |
| 图片输入 | 默认”自动识别”；只有确认模型支持图像理解时才手动”启用” |
| 思考等级 | 支持 `off` / `low` / `medium` / `high` / `xhigh` / `max`；接口拒绝时降低等级 |
| 系统提示词 | 追加到内置提示词之后，不会替换内置规则 |
| 自定义请求头 | 可选，每行一个 `Name: Value`，按中转站文档配置 |

保持“源码编辑模式”为默认的**真实页优先**。“解包镜像基准”仅用于测试。MCP 写入后由用户手动保存。需要写入前快照时，在“备份与恢复”中启用。使用 `search_web` 联网搜索，默认使用 Keenable 的无密钥接口。其他平台可在“AI 其他设置”中启用并填写 API 密钥。

预设站点包括 Right（推荐中转）、DeepSeek、智谱 GLM、千问/通义、Kimi、MiniMax、豆包、OpenAI、Claude、Gemini。

保存前先测试连通性；测试成功只表示当前配置当时可用，中转站或具体模型线路后续仍可能发生故障。

## AI SKILL 系统

内置 AI 对话可加载 `SKILL.md` 工作流。通过”AutoLinker 设置 → AI SKILL”管理，或点击对话页顶部 SKILL 按钮。

- 全局：`{易语言目录}\AutoLinker\Skills\<name>\SKILL.md`
- 工程级：`<工程目录>\.agents\skills\<name>\SKILL.md`（重名时优先）

从 **本地添加** 页签添加目录、`SKILL.md` 或 ZIP。目录和 `SKILL.md` 可复制到管理目录或引用原路径；ZIP 只复制。父目录或 ZIP 包含多个 skill 时逐个选择。移除原路径引用不会删除源文件。

也可从 **skills.sh** 页签或 **GitHub** 仓库 URL 安装。安装 skill 不会运行其中的脚本；执行本地命令仍会触发确认流程。只安装可信来源。

## 本地 MCP 服务器

- 监听 `http://127.0.0.1:19207/mcp`。`19207` 为固定网关端口；各 IDE 实例使用从 `19208` 开始的内部后端端口。外部工具始终连接 `19207`。
- 启动日志：`[AutoLinker][LocalMCP] 本地 MCP 服务已启动：http://127.0.0.1:19207/mcp`
- 协议：JSON-RPC 2.0、Streamable HTTP。`initialize` 可协商 `2025-11-25` / `2025-03-26` / `2024-11-05`，未知版本回退到 `2025-11-25`。支持方法：`initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`、`DELETE /mcp`。
- 安全：仅绑定 `127.0.0.1`；拒绝包含非空 `Origin` 的浏览器请求；不支持 CORS / Bearer token。外部调用不弹审批窗口，但仍执行工具白名单、参数校验、工作区刷新和源码 SHA-256 CAS。4 个固定工作线程，连接队列最多 32 个，过载返回 HTTP 503。不要暴露到局域网或互联网。

### 外部 Agent 配置

**Claude Code**（`~/.claude.json` 或工程 `.mcp.json`）/ **Gemini CLI**（`~/.gemini/settings.json`）：

```json
{ "mcpServers": { "AutoLinker": { "type": "http", "url": "http://127.0.0.1:19207/mcp" } } }
```

**Codex**（`~/.codex/config.toml`）：

```toml
[mcp_servers.AutoLinker]
url = "http://127.0.0.1:19207/mcp"
```

**Cursor / Windsurf**：MCP 设置 → 名称 `AutoLinker`，类型 `http` / `streamable_http`，URL `http://127.0.0.1:19207/mcp`。

**Antigravity CLI**：`%USERPROFILE%\.gemini\antigravity\mcp_config.json`。

### 多实例路由

同时打开多个 IDE 时，先调用 `list_instances` 查看实例（工程路径和当前页面），再使用 `instance_id` 调用 `select_instance`。选择结果按 `Mcp-Session-Id` 隔离。选中的实例关闭时，AutoLinker 会要求重新选择，不会静默切换。占用 `19207` 的 IDE 退出时，存活实例会接管网关，客户端继续重连同一地址即可。

### 代码读取技术原理

AutoLinker 不直接解析或修改加密的 `.e` 文件。准备工作区时，先从当前 IDE 内存工程导出临时快照（含未保存修改），再调用 e-packager 的 `unpack` 命令，将快照解包到 `%TEMP%/AutoLinker/workspace-mirror/` 下的实例专用目录。`list_files`、`search_code`、`read_file` / `read_files` 和 `read_code_item` 读取的都是这个文本镜像。

完整镜像不只包含当前工程源码：

| 镜像目录 | 可读取的内容 |
| --- | --- |
| `src/` | 当前 `.e` 工程解包后的程序集、类、固定表和窗口相关文件 |
| `ecom/` | 当前工程引用的 EC 模块解包后的源码，可查找模块命令的实现和调用方式 |
| `elib/` | 当前工程所用支持库的公开信息，包括支持库通过 `GetNewInf` 等公开描述提供的命令、数据类型和接口 |
| `header/` | e-packager 生成的其他声明或头部参考信息 |

`ecom/`、`elib/` 和 `header/` 只用于读取和搜索，不能通过源码写入工具修改。`elib/` 展示的是支持库公开接口，不是对 `.fne` 内部 C/C++ 实现的反编译。修改当前工程时，AutoLinker 只允许把可写的 `src/` 文本映射回 IDE 程序项，并通过真实页哈希防止覆盖较新的修改。

### 读写模型（外部 Agent 必读）

- 内置 AI 每轮以 `full` 模式自动准备镜像。**外部 MCP 会话首次访问镜像或 TXT 源码前必须调用一次 `refresh_workspace_mirror`**；默认原生窗口 XML 读写无需此步骤。`mode` 可取 `auto` / `main_only` / `full`。镜像由 e-packager 解包到 `%TEMP%/AutoLinker/workspace-mirror/`，包含未保存修改，不触碰源码目录。
- 读取工具使用镜像相对路径（`list_files`、`search_code`、`read_file`、`read_files`、`read_code_item`）。大文件返回 `next_source_byte_offset` 供分页；后续请求应传回上一页非零的 `mirror_generation`。
- 编辑前，调用 `read_real_file` 获取分页视图和 `code_hash`（CAS 基线）。普通 TXT 直接写入 IDE；窗口 XML 经原生二进制模型事务写入，不依赖 e-packager/EideCore；结构验证不等于编译。
- 写入操作必须携带 SHA-256 `expected_base_hash`（恢复时使用 `expected_current_hash`），防止基于过期版本覆盖。
- `src/*.xml` 支持窗口、控件、菜单、属性、层级及事件编辑。已有窗口先 `read_real_file`，再用 `write_file`、`edit_file`、`multi_edit_file` 或 `write_window` 提交；新窗口用 `write_window`，基准哈希传空串，文件名须匹配窗口名。默认使用原生二进制模型事务，不依赖 e-packager/EideCore；原始内存快照用于失败恢复，不自动保存 `.e`。XML 读写不要求镜像，后续 TXT 读取和搜索需刷新失效镜像。
- 窗口直属同级控件按 XML 先后从前景到背景排列；底板标签放在覆盖内容之后。重叠控件未显示时先检查层叠顺序，不要删除图块、整体倒序或把普通标签当容器。`verified=true` 不是视觉或交互验证。
- 新事件绑定 `所属程序集::_控件名_事件名`，由 IDE 自动生成正确签名。每条绑定用独立处理器；原生后端拒绝非空 `code_files`，正文刷新镜像并读取 TXT 后另行修改，两次操作不是原子提交。成功支持一次 Undo/Redo；窗口整体删除、改名和更换绑定程序集未开放。
- 原生窗口事务支持一次 Undo/Redo，不调用 EideCore 预检；旧 `packager_research` 路线的工程重载可能重置撤销、光标和断点，并在 EideCore 可用时进行 `validate`。检查实际 backend、`verified`、失败时的 `rolled_back` / `rollback_skipped`；并发修改或响应超时后先核对状态，不盲目重发。结构验证或加载成功均不代表视觉、交互或编译验证通过。详细参数见下方 MCP API 参考。
- 窗口整体替换必须读完 XML 分页并去掉行号，保留无关节点及已有原始属性。删除控件只移除目标控件及子树；解绑只移除对应 `.事件`，处理器正文默认保留，自动改名见 `event_handler_changes`；新增方法见 `generated_event_handlers`。不要因删除控件顺便删除方法。
- 窗口结果先读 `transaction_status`：`no_changes` 没有执行原生提交；`committed` 是内存提交成功；`not_committed` 是本事务未提交；`rolled_back` 是已恢复原快照；`recovery_required` 必须先只读核对当前工程和安全快照。镜像刷新失败不等于提交失败，应先刷新镜像，不能重新执行已成功写入。
- 失败按 `error_code/failure_stage/message/hint/retry_action` 处理。`/methods/N` 仅是差异位置，需比较字段值和两侧方法 ID/名称，不能直接断言事件错位或只能设计器删除。不原样重试失败写入，不换 `write_file/edit_file/write_window` 绕过同一事务，不清空扩展数据或删除源码来消除差异。超时后结果未知，先核对状态；准确步骤见 [窗口 API 与结果判读](references/mcp-api.md#write_window)。
- 窗口程序集代码仍可通过对应的 `src/*.txt` 编辑，包括修改已有控件事件子程序的代码实现；但新增事件子程序不代表已建立控件事件绑定。固定表（常量、全局变量、DLL 声明、数据类型）可通过对应路径编辑，程序集变量会以 IDE 可接受形式写回。
- 需要了解模块或支持库时，使用 `list_files` / `search_code` / `read_files` 检索 `ecom/` 和 `elib/`。不要因为它们出现在镜像中就将其当作当前工程的可写源码。

### 工具集（`tools/list`）

需要查询、生成或排查 MCP 请求时，必须读取 [完整 MCP API 参考](references/mcp-api.md)。该参考以当前代码中的公开目录和参数校验为准，包含协议级方法、HTTP 会话操作、30 个 `tools/list` 工具、参数及嵌套参数、默认值、取值范围、调用前置条件、关键返回字段和错误处理。

工具按用途分为：工作区刷新与镜像读取、真实页 CAS 编辑、IDE 状态与编译、公网页面访问、多实例路由。标准调用顺序是 `initialize` → 必要时 `list_instances` / `select_instance` → `get_current_eide_info` → 按工具需要准备镜像 → 读取/编辑/编译工具。仅进行默认原生 XML 读写时无需镜像；随后编辑事件正文前再刷新并读取 TXT。不要根据本节摘要猜测参数；实际调用前查阅子文档中的对应工具条目。

## EideCore 工具编译

安装 EideCore 后，AI/MCP 的普通及静态 EXE/DLL 编译使用独立核心，返回 `backend="eidecore"`；黑月、发布 EC、核心缺失或直接启动 e.exe 的无头编译使用原流程。编译当前未保存内存快照，校验目标 PE 与 SHA-256 后替换输出，失败保留旧产物；新工程需先建立 `.e` 磁盘路径。错误定位使用返回的源码片段，不将原生行号直接套到镜像 TXT。

## 无界面命令行编译

直接启动 `e.exe`，支持普通编译和黑月编译：

```powershell
"C:\path\to\e.exe" "D:\demo\demo.e" `
  --autolinker-headless-compile `
  --autolinker-output "D:\demo\build\demo.exe" `
  --autolinker-target auto `
  --autolinker-result "D:\demo\build\compile-result.json" `
  --autolinker-invocation-id "compile-001"
```

**普通编译参数**：
- `--autolinker-target`：`auto` | `win_exe` | `win_console_exe` | `win_dll` | `ecom`
- `--autolinker-static`：静态编译（仅适用于 EXE/DLL）

**黑月编译参数**：
- `--autolinker-blackmoon asm|cxx|vcxx`：启用黑月编译（分别对应汇编、C/C++、VC++模式）
- 黑月编译不要同时传 `--autolinker-static`
- 直接调用 `compile_with_output_path` 时必须显式设置 `compiler="blackmoon"`，完全省略 `static_compile`，目标仅允许 `auto` 或当前 EXE/DLL 工程类型
- 参数冲突会返回 `error` 和可操作的 `hint`，不会隐式切换编译器

结果文件：
- 省略 `--autolinker-result` 时，生成 `<输出文件>.headless.<invocation-id>.json` 和兼容文件 `<输出文件>.headless.json`（原子更新）
- `{易语言目录}\AutoLinker\Log\headless_compile_last.json` 是最近一次结果（原子更新），并发调用不应依赖它区分各自结果
- 显式传入 `--autolinker-result` 时，并发调用方应使用不同路径

配置在跨进程锁保护下临时切换，编译结果收集后恢复。详细说明及回归方法见 [黑月编译验证](../../docs/blackmoon-compile-verification.md)。

## 构建和测试 AutoLinker（贡献者）

构建 `fne_release` / x86（VS2026 VC++、ISO C++20）：

```powershell
MSBuild.exe ..\AutoLinker.vcxproj /t:Build "/p:Configuration=fne_release;Platform=Win32" /m
```

`MSBuild.exe` 位置因计算机和 VS 版本而异，请先定位可执行文件。

测试编译后的支持库：先关闭易语言主程序释放 `AutoLinker.fne` 文件锁，再将 `AutoLinker.fne` 复制到 IDE 的 `lib` 目录；然后打开 `eproj/` 下的 `.e` 文件测试。加载时 MCP 在端口 19207 启动。传递中文页面名称时使用 **UTF-8**。不依赖 IDE 的逻辑可使用 `AutoLinkerTest` 工程测试。排查真实场景问题时，使用 `e5.95.exe` 打开目标文件、操作 AI 对话，并结合日志目录分析。

## 兼容性和问题反馈前提

回答或排查 AutoLinker 问题时，记录以下环境信息；缺少信息时先根据错误原文定位阶段，不要中断已有日志和代码的分析：

1. 确认操作系统不是 Windows 7。
2. 确认易语言为 **5.6 及以后 x86**，并核对具体功能的 ABI 校验和实际测试范围；不能仅按版本字符串推断兼容。
3. 确认已更新到**最新版 AutoLinker**。
4. 记录同时加载的其他第三方插件或支持库。遇到闪退、异常行为或疑似冲突时，在测试副本中逐项禁用额外插件作对照，保留工程所需依赖。
5. 提供实际启动的 EXE 路径和哈希、AutoLinker 版本、复现步骤和对应 PID 的日志。用户不知道易语言版本时，可以直接检查其 EXE；文件名、目录名和版本资源均不足以证明内部接口兼容。

不要在易语言版本不受支持、AutoLinker 不是最新版或插件冲突尚未排除时，直接将现象判定为 AutoLinker 缺陷。

### 按错误原文定位原因

收到报错、失败的工具结果或日志时，读取 [错误原因与排查参考](references/troubleshooting.md) 中对应类别。该参考包含原始错误/trace、源码触发条件、下一步验证、重试边界，以及已检查的 EXE 指纹。

先解释错误能证明什么，再列仍需验证的原因。特别注意：`memory_entry_unavailable` 表示入口解析或校验失败，不能直接断言版本过旧、工程损坏或内存不足；`tool_response_timeout` 可能发生在操作已执行之后，不能自动重发写入或编译。需要核对 MCP 参数时再查 [MCP API 参考](references/mcp-api.md)。

## 常见问题

### AI 对话响应很慢？

“慢”主要是模型、API 服务商或网络响应速度问题。优先更换模型或接口站点，并检查网络和服务商状态，不要先按 AutoLinker 性能问题排查。

### 对话因网络错误失败、中断或突然不可用？

出现连接失败、超时、断流、HTTP 5xx 或请求一度可用后又失败时，优先检查**中转站网络**和**中转站当前模型线路的可用性**，不要先判定为 AutoLinker 缺陷。中转站本身可访问，不代表所选模型线路一定可用。

1. 在”AutoLinker 设置 → AI 接口”重新执行连通性测试，并查看中转站公告或服务状态。
2. 在同一中转站切换到另一个确定可用的模型测试，判断是否仅当前模型线路故障。
3. 切换到另一个可用中转站测试，判断是否为原中转站的网络、限流或上游故障。
4. 再检查本机网络、代理、API 密钥、余额、Base URL 和接口协议。
5. 只有多个独立可用的中转站和模型均能稳定复现同一问题时，再结合 AutoLinker 日志继续排查程序问题。

### 外部 Agent 调不通 MCP，或用一会后又无法调用？

此类现象优先按外部 Agent 工具的 MCP 配置或会话权限问题排查：

1. 确认 AutoLinker 启动日志已显示本地 MCP 服务运行在 `http://127.0.0.1:19207/mcp`。
2. 确认外部工具的 MCP 配置指向固定网关端口 `19207`，而不是 `19208` 及以上的内部后端端口。
3. 配置 MCP 后，检查外部工具是否还要求在**当前会话**中单独启用或授权 AutoLinker MCP。有些工具只保存服务器配置，不会自动为每个会话开放 MCP 权限。
4. 确认外部工具能够直接列出并调用 AutoLinker MCP 工具。如果它转而编写 `.py`、PowerShell 脚本或 CMD 命令来请求 MCP，通常说明其原生 MCP 没有配置好、没有启用，或当前会话没有权限；先按该外部工具的文档修正配置和授权。
5. 外部工具种类和版本众多，应自行查阅对应工具的 MCP 使用说明；AutoLinker 只能保证本地 MCP 服务和协议行为，不能逐一负责所有外部工具的安装、配置和会话授权。

### AI 服务连通性测试失败？

优先确认中转站网络和所选模型线路当前可用，再检查 API 密钥是否带有多余空格、Base URL 和协议是否匹配、账户余额，以及访问 OpenAI/Claude 所需的海外网络是否连通。

### e-packager 无法下载或正确解压？

先在”AutoLinker 设置 → 关于 → 组件更新”中检查并安装 e-packager。如果自动下载失败、下载后无法正确解压，或长时间卡住，不要反复等待，建议手动获取工具包：

1. 打开 https://github.com/aiqinxuancai/e-packager（或其 Releases 页面）下载最新 Release。
2. 如果无法访问 GitHub，也可从 AutoLinker 相关交流群的群共享中获取 e-packager。
3. 将下载包解压到 `{易语言安装目录}\tools`，并确认最终文件位于 `{易语言安装目录}\tools\e-packager.exe`，不要多套一层压缩包目录。
4. 重启易语言 IDE，再调用或重试 `refresh_workspace_mirror`。

更新 `AutoLinker.fne` 时，如果自动解压、PowerShell 或退出后替换仍失败，先关闭易语言 IDE，从 AutoLinker Releases 或相关交流群群共享获取 `AutoLinker.fne`，再手动替换 `{易语言安装目录}\lib\AutoLinker.fne`。

### AbiResolver 日志在哪里？

入口匹配、Hook 校验和特征扫描只写入 `AutoLinker/Log/autolinker_pid<PID>.log`，不显示在 IDE 输出中。按 PID 和时间查日志；IDE 输出没有这些诊断不代表没有执行校验。

### 配置文件在哪里？

配置文件位于 `{易语言安装目录}\AutoLinker\AIConfig.json`。

## 参考资料

- 白皮书：https://github.com/aiqinxuancai/Awesome-E-Agent
- e-packager：https://github.com/aiqinxuancai/e-packager
- 核心库静态实现参考：https://github.com/zhongjianhua163/BlackMoonKernelStaticLib
