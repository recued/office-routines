# OfficeRoutines for DeepSeek Harness

This [DSH](https://github.com/deepseek-ai/deepseek-harness) plugin connects
[OfficeRoutines](https://github.com/recued/office-routines), so the agent can
read and change Excel, Word, and PowerPoint files, and documents open in
Office.

[中文说明](#中文说明)

## Install

1. Install OfficeRoutines from its
   [releases](https://github.com/recued/office-routines/releases), and
   [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI#for-humans).
2. Add the plugin, then restart DSH:

   ```sh
   dsh plugin --profile web add @recued/dsh-officeroutines
   ```

The plugin finds `ofrt` on PATH, then where the OfficeRoutines installers put
it: the Mac app, `~/.local/bin` on Linux, and
`%LOCALAPPDATA%\Programs\OfficeRoutines` on Windows. When the Office companion
is set up, the plugin also passes its connection file, so the agent can change
documents open in Office. The tools are named `mcp__officeroutines__…`.

It needs DSH 0.2.2-rc.5 or a later 0.2 release, in a profile with DSH's MCP
server manager, such as `web`.

## Configure

Without `allowFolders`, the agent can open any file your account can. To limit
saved files to chosen folders, override the plugin's row in the profile's
`cordis.patch.yml`, then restart DSH. Each folder must exist, and subfolders
are included. The plugin still passes the Office companion's connection file.

```yaml
- id: officeroutines-plugin
  config:
    allowFolders: [~/OfficeJobs, ~/Reports]
```

`command` sets the path of `ofrt`. `args` replaces every argument, including
the companion's connection file, so it cannot be combined with
`allowFolders`.

```yaml
- id: officeroutines-plugin
  config:
    command: /Applications/OfficeRoutines.app/Contents/MacOS/ofrt
    args: [job, mcp, --allow-folder, /Users/me/Reports]
```

`ofrt job mcp install dsh` connects DSH to OfficeRoutines without npm. Use one
or the other: both name the server `officeroutines`.

## 中文说明

此 DSH 插件连接 [OfficeRoutines](https://github.com/recued/office-routines)，
让智能体读取和修改 Excel、Word 和 PowerPoint 文件，以及在 Office 中打开的文档。

1. 从 [发布页面](https://github.com/recued/office-routines/releases) 安装
   OfficeRoutines，并安装 [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI#for-humans)。
2. 添加插件，然后重启 DSH：

   ```sh
   dsh plugin --profile web add @recued/dsh-officeroutines
   ```

插件先在 PATH 中查找 `ofrt`，再查找安装程序的默认位置：Mac 应用、Linux 的
`~/.local/bin`，以及 Windows 的 `%LOCALAPPDATA%\Programs\OfficeRoutines`。设置好
OfficeRoutines 配套程序后，插件还会传入它的连接文件，让智能体修改在 Office
中打开的文档。工具名称以 `mcp__officeroutines__` 开头。

需要 DSH 0.2.2-rc.5 或更高的 0.2 版本，并使用带有 MCP 服务器管理器的配置（如
`web`）。

未设置 `allowFolders` 时，智能体可以打开当前账户能访问的任何文件。要只允许指定的
文件夹，请按上面的示例在配置的 `cordis.patch.yml` 中覆盖 `officeroutines-plugin`
这一行，例如 `allowFolders: [~/OfficeJobs, ~/Reports]`，然后重启 DSH。每个文件夹
必须已存在，子文件夹也包括在内；插件仍会传入配套程序的连接文件。`command` 指定
`ofrt` 的路径；`args` 会替换全部参数（包括连接文件），因此不能与 `allowFolders`
同时使用。

`ofrt job mcp install dsh` 无需 npm 也能连接 DSH。两者只选其一：它们都把服务器
命名为 `officeroutines`。

## License

MIT
