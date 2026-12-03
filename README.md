# dsh-microsoft-todo

把 **Microsoft To Do（微软待办）** 接进 DeepSeek Harness 的插件：在对话里管理清单/分类、任务、提醒和重复规则，并用一个手机/电脑浏览器控制台随时查看；还可以配置 **自动化规则**，让插件在每天/每周/固定间隔到点时自动补提醒、顺延逾期任务、按关键词归类、生成摘要或每周回顾。

- 工具名：`todo_status`、`todo_sign_in`、`todo_lists`、`todo_tasks`、`todo_create_task`、`todo_update_task`、`todo_delete_task`、`todo_remind`、`todo_digest`、`todo_batch`、`todo_automations`、`todo_open`
- 控制台：插件在本机启动一个小型 HTTP 服务（默认端口 `37421`），手机扫码即可访问
- 数据：直连 Microsoft Graph，所有写入都会同步到你手机/电脑上的 To Do 应用
- 隐私：Microsoft 令牌只保存在本机（DSH credentials 记录），控制台用一次性随机访问令牌保护
- 兼容：DSH `>=0.2.0-rc.2 <0.3.0`（已在 `0.2.2-rc.5` 上验证）

## 兼容性

插件通过 `engines.dsh` 声明 DSH 版本范围。DSH 装载时会优先用 `engines.dsh` 判定兼容性；没有该字段时才回退为逐个校验 `@deepseek-ai/dsh-*` 形式的 peer 范围。

从 `0.1.2` 升级到 `0.1.3` 只调整了元数据，`lib/` 下的运行时代码没有功能性改动：

| 项目 | 0.1.2 | 0.1.3 |
| --- | --- | --- |
| `engines.dsh` | 未声明 | `>=0.2.0-rc.2 <0.3.0` |
| `@deepseek-ai/dsh-credentials` | `0.2.0-rc.2`（精确） | `>=0.2.0-rc.2 <0.3.0` |
| `@deepseek-ai/dsh-home-paths` | `0.2.0-rc.2`（精确） | `>=0.2.0-rc.2 <0.3.0` |
| `@deepseek-ai/dsh-tools` | `0.2.0-rc.2`（精确） | `>=0.2.0-rc.2 <0.3.0` |
| `@deepseek-ai/cordis` | `~4.0.4` | `~4.1.0` |
| `@deepseek-ai/schemastery` | `~3.18.4` | `~3.19.0` |

旧版本用精确版本钉死了三个 dsh 包，在 `0.2.2-rc.5` 上会被判定为不兼容而拒绝装载。

## 功能

### 清单（分类）
To Do 里的「清单」就是最上层的分类容器。插件可以：

- 查看所有清单及「未完成 / 今天 / 逾期」数量
- 新建、改名、删除清单
- 把任务移动到另一个清单（复制任务字段与子步骤后删除原任务，任务 id 会变化）

### 任务
- 标题、备注、重要性、类别标签（Outlook categories）、子步骤（checklist items）
- 截止时间、提醒时间（To Do 的服务端提醒）、重复规则（每天/每周/每月/每年）
- 完成、恢复未完成、删除
- 批量：按视图/清单/关键词筛选后批量完成、顺延、移动、补提醒或删除（支持 `dryRun` 预览）

> 说明：To Do 的「My Day」和清单分组目前没有稳定的 Graph API，插件不假装支持；「类别标签」写入后主要在 Outlook 侧可见。如果你要的是界面上的分类，请用**清单**。

### 提醒
- 给单个任务设置/修改/关闭提醒
- `todo_remind action=sweep`：扫描未来 N 小时内到期的未完成任务，给缺少提醒或提醒已过期的任务补上「提前 X 分钟」提醒
- To Do 提醒由 Microsoft 推送，安装 To Do 应用的手机/电脑会自动收到；插件不需要常驻在后台

### 自动化
规则保存在本机，到点由插件宿主直接执行，不依赖你正在对话：

| 动作 | 作用 |
|---|---|
| `digest` | 生成今日/本周摘要；可保存成一条 To Do 任务 |
| `reminder_sweep` | 给未来 N 小时内到期、但提醒缺失/过期的任务补提醒 |
| `reschedule_overdue` | 把逾期未完成任务顺延到「今天/几天后」的指定钟点 |
| `auto_categorize` | 标题或备注命中关键词时，自动移动到目标清单 |
| `weekly_review` | 生成一条「每周回顾」任务，把本周重点任务列成子步骤 |
| `auto_complete` | 自动完成命中关键词且创建超过 N 天的任务（谨慎） |
| `cleanup_completed` | 清理 N 天前完成的任务（默认只预览；创建规则时必须显式确认） |

## 安装

本插件是标准的 DSH bundle。安装方式任选：

### 方式 A：从 tarball 安装（推荐，适用于本地开发）

```bash
cd /path/to/dsh-microsoft-todo
npm pack            # 生成 dsh-microsoft-todo-0.1.3.tgz
```

然后在 DSH 的 **插件** 页面安装，或让助手调用：

```text
plugin_manager install_bundle target="file:/绝对路径/dsh-microsoft-todo-0.1.3.tgz"
```

> 注意：不要用 `link:` 把插件软链到 profile 目录之外。当前 DSH 桌面宿主对 profile 外的 `link:` 包不提供 `@deepseek-ai/*` 运行时解析，会报 `failed to import`。tarball / 复制到 profile 内的真实目录都可以正常工作。

### 方式 B：复制到 profile（手动）

```bash
cp -R dsh-microsoft-todo "$DSH_HOME/profiles/desktop/node_modules/"
```

再把 `dsh-microsoft-todo` 加入 `$DSH_HOME/profiles/desktop/package.json` 的 `dsh.profile.bundles`。

### 方式 C：发布到 npm 后

```text
plugin_manager install_bundle target="dsh-microsoft-todo"
```

### 更新已安装版本

代码改动后需要重新打包并重装（tarball 安装是真实目录，不会自动跟随源码）：

```bash
npm pack
# 在 DSH 插件页移除旧版本，或：
plugin_manager install_bundle target="file:/绝对路径/dsh-microsoft-todo-<版本>.tgz"
```

## 首次登录

1. 对助手说「登录微软待办」，或调用 `todo_sign_in action=start`。
2. 插件返回一个 **设备码** 和微软登录链接（`https://login.microsoft.com/device`）。
3. 在电脑或手机上打开链接，输入设备码，用你的 Microsoft 账号登录并同意权限。
4. 登录成功后对助手说「检查登录状态」，或调用 `todo_sign_in action=status`。

权限范围：`offline_access Tasks.ReadWrite User.Read`（只读写你自己的 To Do，不读取邮件/文件）。

### 用哪个 client id？

插件默认使用 **Microsoft Graph Command Line Tools** 这个公共客户端（`14d82eec-204b-4c2f-b7e8-296a70dab67e`），因此开箱即可登录、不需要 Azure 应用注册。它适合个人试用；如果你要长期使用或分发给别人，建议换成自己的 Azure 应用：

1. Azure Portal → App registrations → 新建应用，账户类型选「任何组织目录 + 个人 Microsoft 账户」。
2. Authentication → 启用 **Allow public client flows**（公共客户端流），不需要 client secret / redirect URI。
3. API permissions → Microsoft Graph → Delegated → 添加 `Tasks.ReadWrite`、`User.Read`、`offline_access`。
4. 在 DSH 插件配置或控制台「设置」里填入 client id。控制台保存的自定义 client id 会覆盖内置值；如果 `cordis.patch.yml` 里写了 `clientId`，则以配置为准。

## 手机控制台

插件启动后，电脑浏览器访问工具返回的链接即可；手机扫码更方便：

- 对助手说「打开待办控制台」→ `todo_open target=console`
- 控制台「设置」页显示二维码，扫码仅在本机浏览器有效
- 二维码里的链接包含访问令牌，**不要截图外传**

控制台功能：任务列表/筛选、快速添加、编辑任务（清单/截止/提醒/备注/子步骤）、清单管理、自动化规则管理、登录/退出、二维码与令牌重置。

### 安全模型

- 默认且强制监听 `127.0.0.1:37421`，用 48 位随机十六进制令牌保护所有页面和 API
- 首次访问 `/t/<token>/` 后写入 `HttpOnly; SameSite=Strict` Cookie，有效期 8 小时
- 所有写操作要求 JSON body + `x-mt-console` 请求头（CSRF 防护）
- Microsoft 令牌不出宿主进程，浏览器只能看到 To Do 数据
- 不再提供局域网访问：`host: 0.0.0.0` 会被忽略并给出警告，避免令牌与待办内容走明文 HTTP

## 配置

`$DSH_HOME/profiles/desktop/cordis.patch.yml` 中给 `dsh-microsoft-todo` 行加配置（全部可省略）：

```yaml
- id: dsh-microsoft-todo
  config:
    host: 127.0.0.1        # 固定回环；0.0.0.0 会被忽略
    port: 37421            # 端口被占用时自动尝试 +1 … +9
    timeZone: Asia/Shanghai
    clientId: ''           # 留空 = 内置公共客户端
    tenant: common         # common / consumers / organizations / 租户 id
    scopes: 'offline_access Tasks.ReadWrite User.Read'
    notifications: true    # 自动化结果使用系统通知（macOS/Linux）
    openBrowser: true      # todo_open 是否自动打开本机浏览器
    taskLimit: 400
```

改完配置后 DSH 会热重载插件；控制台端口变化时请重新获取链接。

## 使用示例

```text
帮我看一下微软待办里今天要做什么
把「写周报」加到工作清单，今天 18:00 截止，提前 30 分钟提醒我
把本周所有逾期的任务顺延到今天 20:00
给未来两天到期的任务都补一个提前 1 小时的提醒
新建一个每天 9 点的自动化，生成今日摘要并发系统通知
打开待办控制台，我要用手机看
```

## 数据与隐私

- 状态文件：`$DSH_HOME/plugin-data/dsh-microsoft-todo/state.json`（自动化规则、控制台令牌、账户摘要、运行日志；不含 Microsoft 令牌）
- Microsoft 令牌：`$DSH_HOME` 下的 DSH credentials 记录 `<owner>/graph`（只在本机）
- 自动化日志最多保留 200 条
- 退出登录会删除本机令牌；To Do 里的任务不受影响

## 已知限制

- 需要账户的 To Do 服务可用；部分工作/学校账户可能返回 `MailboxNotEnabledForRESTAPI`，这是微软侧限制
- 共享清单功能有限，可能需要额外权限或管理员同意
- 移动任务 = 复制 + 删除，任务 id 会变化，完成时间/历史不会完整保留
- `reminderDateTime` 是 To Do 的服务端提醒；如果设备没装 To Do 或通知被关闭，不会弹出
- 自动化只在 DSH 宿主运行时执行；DSH 关闭期间不会补跑太久以前的任务（每日/每周规则有 10 分钟补跑窗口）
- 控制台页面可通过 `http://127.0.0.1:<端口>/t/<令牌>/` 访问；令牌被重置后旧链接立即失效

## 开发与测试

```bash
node --test test/*.test.js
```

测试不需要真实 Microsoft 账号：用假的 Graph 客户端/凭据服务覆盖清单、任务、提醒、摘要、自动化和控制台 HTTP 流程。

## 第三方

- 二维码生成：[qrcode-generator](https://github.com/kazuhikoarase/qrcode-generator)（MIT，Kazuhiko Arase），见 `lib/vendor/qrcode.js` 头部版权声明
- 其余代码为本插件原创，MIT License
