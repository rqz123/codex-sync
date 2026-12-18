# Codex 本地对话（Session）选择性备份与跨机迁移工具

## 1. 背景与目标

在多台 Windows PC 上使用 Codex 时，若通过远程连接（Connections）在 Host 端查看并控制 Remote 端的对话，历史对话的 `.jsonl` 日志实际仍保存在 Remote 端本地。

为了方便日常把指定对话从 **Remote PC** 迁移并合并到 **Host PC**，同时将导出的对话包用于后续归档或二次处理，本工具提供：

* **图形界面（默认）**：双击 `codex-session-sync.cmd` 打开，在「导出」「导入」两个选项卡中完成全部操作。
* **`Export`**：在来源电脑上列出本地对话，按名称搜索、按日期筛选、勾选后导出为自包含备份包。
* **`Import`**：在目标电脑上读取备份包，预览每个会话的状态，按 thread ID 向现有 SQLite 数据库增量导入单条对话；兼容复制旧式 `sessions`，并去重合并 `session_index.jsonl`。
* **来源过滤**：只列出 `originator = "Codex Desktop"` 的桌面端主对话；排除真正的 VS Code 对话、来源不明记录，以及 subagent、Guardian 等内部线程。注意 Codex Desktop 的兼容字段 `source` 也可能写成 `vscode`，因此不能单独用 `source` 判断。

---

## 2. 已确认的环境信息

| 角色 | 计算机名 | `CODEX_HOME` | `sessions` 文件数 | 备注 |
| --- | --- | --- | --- | --- |
| Remote（被控端 / PC-A） | `DTEN-RICHARD` | `C:\Users\qz999\.codex` | 17 | `Connections -> Control this PC` 已开启允许连接 |
| Host（主控端 / PC-B） | `RZHANG-LAPTOP` | `C:\Users\qz999\.codex` | 22 | `Connections -> Control other devices` 已连接 `DTEN-RICHARD` |

* 关键文件：
  * 会话元数据：`%CODEX_HOME%\state_5.sqlite` 的 `threads` 及关联表
  * 分页对话内容：`%CODEX_HOME%\thread_history_1.sqlite` 的 `thread_items`、`thread_turns`、`thread_history_projection_state` 等表
  * 兼容日志：`%CODEX_HOME%\sessions\YYYY\MM\DD\rollout-<时间>-<会话ID>.jsonl`，新版 Codex 迁移完成后可能删除该文件，因此不能再把它当作唯一数据源
  * 已归档会话：`%CODEX_HOME%\archived_sessions\`
  * 会话名称索引：`%CODEX_HOME%\session_index.jsonl`，每行 `{"id","thread_name","updated_at"}`；同一会话改名后会有多行，以 `updated_at` 最新的一行为准
  * 编码：**UTF-8 无 BOM**、`\n` 换行。Windows PowerShell 5.1 的 `Set-Content -Encoding UTF8` 会写入 BOM，可能导致 Codex 解析第一行失败，因此工具统一用 .NET 方法写出无 BOM 文件

---

## 3. 文件清单

```text
codex-sync\
├── codex-session-sync.ps1   # 主脚本（图形界面 + 命令行），UTF-8 带 BOM 保存，PS 5.1 才能正确显示中文
├── codex-session-sync.cmd   # 双击启动图形界面
├── tests\
│   └── db-roundtrip.ps1     # 临时数据库副本上的单会话增量导入与 v2 兼容测试
└── doc\
    └── PRD.md               # 本文档
```

无需额外安装依赖：使用 Windows 自带的 PowerShell 5.1、.NET WinForms 和 `winsqlite3.dll`；恢复 `.jsonl.zst` 时复用 Codex Primary Runtime 自带的 `libzstd.dll`。SQLite 与 Zstandard 都通过脚本内置的轻量 P/Invoke 访问层调用。

---

## 4. 导出包目录结构

每次导出会在输出目录下生成一个带主机名与时间戳的独立文件夹：

```text
<输出目录>\
└── DTEN-RICHARD_20261217_120500\
    ├── manifest.json          # 元数据：来源主机、导出时间、每个会话的 id / title / root / rel_path / cwd
    ├── session_index.jsonl    # 仅包含所选会话的索引行（UTF-8 无 BOM）
    ├── database\
    │   └── <会话ID>\          # 仅含所选 conversation 的逐表 JSONL 记录，不包含整库
    │       ├── state_threads.jsonl
    │       ├── state_thread_attachments.jsonl
    │       ├── history_thread_items.jsonl
    │       ├── history_thread_turns.jsonl
    │       └── ...
    ├── sessions\
    │   └── 2026\12\17\
    │       └── rollout-xxx.jsonl
    └── archived_sessions\     # 仅在勾选「包含已归档会话」并选中归档会话时出现
```

格式版本为 4。数据库包记录源端 schema 版本、每个会话的更新时间、消息数及是否包含 rollout。导入的是所选 thread 的行，不复制或替换 `state_5.sqlite` / `thread_history_1.sqlite` 整库。缺少 `storage` 字段的 v1/v2 旧包仍按 JSONL 包处理。

---

## 5. 使用步骤

### 步骤 1：在 PC-A (`DTEN-RICHARD`) 导出指定对话

1. 双击 `codex-session-sync.cmd`，打开「导出（来源电脑）」选项卡。
2. 选择要迁移的会话：
   * 列表以 `state_5.sqlite` 为主数据源，并合并尚未进入数据库的旧式 JSONL。
   * 只保留 `originator = "Codex Desktop"` 的主对话；`originator = "codex_vscode"`、来源不明、subagent 和 Guardian 内部线程固定排除。
   * **搜索名称**：输入关键词即时过滤，匹配会话名称、工作目录和会话 ID；多个关键词用空格分隔，需同时满足。
   * **修改日期 从 / 到**：勾选日期框后按修改时间过滤。
   * **包含已归档会话**：同时列出 `archived_sessions` 中的会话。
   * 在「选择」列勾选，或选中多行后按 **空格键** 批量勾选；「全选（当前显示）/ 全不选 / 反选」只作用于当前过滤结果。点击列标题可以排序。
3. 确认输出目录（默认 `桌面\CodexExports`，可指向 U 盘或 OneDrive 同步目录），点击 **导出选中会话**。
4. 完成后点击 **打开导出目录** 查看生成的 `DTEN-RICHARD_<时间戳>` 文件夹。

导出时 Codex 可以不退出，但正在进行中的会话可能不完整，界面顶部会显示提示。读取 WAL 数据库失败时，工具会把数据库及现有 sidecar 复制到临时目录进行只读查询，不会修改源数据库。

### 步骤 2：传输导出包到 PC-B

将 `DTEN-RICHARD_<时间戳>` 文件夹通过局域网共享、U 盘或云盘同步目录（如 OneDrive）传到 PC-B。

### 步骤 3：在 PC-B (`RZHANG-LAPTOP`) 导入并合并

1. **完全退出** PC-B 上的 Codex（桌面应用、CLI、VS Code 扩展）。
2. 双击 `codex-session-sync.cmd`，打开「导入（目标电脑）」选项卡。
3. 点击 **浏览...** 选择导出包目录（包含 `manifest.json` 的那一层），列表会显示每个会话的状态：
   * **新会话**：目标数据库没有该 thread ID，将按会话增量插入
   * **已存在（相同）**：更新时间及消息数一致，跳过
   * **已存在但内容不同**：默认不覆盖；勾选「覆盖「内容不同」的会话」后，先备份目标数据库，再只替换该 thread 的相关记录
   * **包内缺少文件 / 路径无效**：跳过并在日志中说明
4. 点击 **导入到 CODEX_HOME**。
5. 重新启动 Codex，在历史列表或 `/resume` 中验证对话是否完整。

### 命令行用法

```powershell
# 打开图形界面（等同于双击 .cmd）
powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1

# 弹出列表窗口多选后导出（没有 Out-GridView 时改为输入编号，如 1,3,5-7）
powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1 -Mode Export -TargetDir D:\CodexBackup

# 按会话名称关键词导出（不弹窗口，导出所有匹配项）
powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1 -Mode Export -Match 周报 -TargetDir D:\CodexBackup

# 按会话 ID 导出（逗号分隔，可与 -Match 组合）
powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1 -Mode Export -Ids 019fce83-38a3-7240-822d-9ca7056f8ba5,01a28501-8743-7150-8fbc-4b0fabd63a57

# 导入
powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1 -Mode Import -PackageDir D:\CodexBackup\DTEN-RICHARD_20261217_120500
```

| 参数 | 模式 | 说明 |
| --- | --- | --- |
| `-Mode` | 全部 | `Gui`（默认）/ `Export` / `Import` |
| `-CodexHome` | 全部 | 默认取 `%CODEX_HOME%`，否则 `%USERPROFILE%\.codex` |
| `-TargetDir` | Export | 导出包父目录，默认 `桌面\CodexExports` |
| `-Ids` | Export | 按会话 ID 导出，逗号分隔 |
| `-Match` | Export | 按会话名称关键词导出，不区分大小写 |
| `-IncludeArchived` | Export | 同时包含 `archived_sessions` |
| `-PackageDir` | Import | 导出包目录（含 `manifest.json`） |
| `-Force` | Import | 已存在但内容不同的会话：备份后覆盖 |
| `-Yes` | Import | 仅对旧式 JSONL 包跳过运行中确认；数据库会话无论是否指定该参数都要求先退出 Codex |

---

## 6. 导入的合并规则与备份

* **数据库会话**：只把所选 thread 的行增量插入 PC-B 现有数据库，不迁移整库。涉及 `threads`、thread 附件/工具/读取状态/模型 ID，以及 history 的 items、turns、projection 等记录。
* **rollout 文件与路径**：来源端存在 rollout 时随数据库会话一并打包；正式 `.jsonl` 已被清理时，依次尝试 `sessions\_cwd_backup\*.jsonl.bak` 和 `.jsonl.zst`。备份文件会验证会话 ID，Zstandard 归档使用 Codex Runtime 自带的 `libzstd.dll` 解压，二者都按数据库中的标准 `.jsonl` 路径恢复打包。导入时复制到目标 `CODEX_HOME` 并把 `threads.rollout_path` 改写为目标路径。数据库内容已相同但目标文件缺失时，也会自动补齐并修复路径。三种来源都不存在时会在导出日志中警告，此类会话可迁移历史，但可能无法继续。
* **冲突**：目标没有 thread ID 时导入；更新时间和消息数一致时跳过；同 ID 但内容状态不同则默认跳过。只有 `-Force` / 界面勾选覆盖时才删除并重建该 thread 的相关记录。
* **项目与分组依赖**：只在目标不存在时补充，使用 `INSERT OR IGNORE`，不覆盖 PC-B 已有项目或分组配置。
* **旧式会话文件**：继续支持 v1/v2 JSONL 包；新文件复制、相同文件跳过、不同文件默认不覆盖。
* **`session_index.jsonl`**：保留本机原有行，追加包内的新行，完全相同的行去重。若本机同一会话已有更新（`updated_at` 更大或相等）的名称，则不追加包内的旧名称，避免把本机改过的名字改回去。
* **备份**：数据库导入前完整备份 PC-B 当前的 `state_5.sqlite`、`thread_history_1.sqlite` 及存在的 WAL/SHM；被覆盖的 rollout 和修改前的 `session_index.jsonl` 也保存在 `%CODEX_HOME%\session-sync-backups\<时间戳>\`。备份整库只用于恢复，导入过程本身绝不会用 PC-A 整库覆盖 PC-B。

---

## 7. 注意事项

* **数据库版本检查**：目标 schema 版本不得低于导出端；如果较旧，工具会拒绝导入并要求先升级 PC-B 的 Codex。目标版本较新时，只写目标仍存在的同名字段。
* **代码与本地路径不会随会话自动迁移**：如果迁移后的对话涉及 PC-A 上特有的本地项目目录或未提交文件，需确保对应文件在 PC-B 上也存在。导入列表中的「工作目录」列可用于核对。
* **导入前务必完全退出 Codex**：数据库包检测到任何 `codex*` 进程都会直接拒绝导入，不能用 `-Yes` 绕过。GUI 可在用户确认后协助结束进程。
* **本地附件与项目文件**：数据库中的附件元数据会迁移，但消息引用的本地附件实体、源代码和 PC-A 特有路径不会自动复制；需要另行同步相应文件。
* **双击没有反应**：`.cmd` 以隐藏控制台方式启动。如果窗口没有出现，在 PowerShell 中运行 `powershell -ExecutionPolicy Bypass -File .\codex-session-sync.ps1` 查看错误信息。
* **编辑脚本时保持 UTF-8 带 BOM**：否则 Windows PowerShell 5.1 会按系统 ANSI 编码读取，中文提示变成乱码。字符串中不要使用中文弯引号 `“ ”`，PowerShell 会把它们当作双引号。
* **后续断开远程**：确认迁移无误后，可在 PC-B 的 `Connections` 关闭 `DTEN-RICHARD`，或在 PC-A 关闭 `Allow connections`。

---

## 8. 后续可扩展方向

* 增加 `-ToMarkdown` 参数：导出时同步将 `.jsonl` 解析渲染为可读的 Markdown 文档。
* 增加附件实体的可选打包与路径重写。
* 将输出目录指向网盘同步目录，实现 A 导出后 B 直接读取导入。
