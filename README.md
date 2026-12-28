# ReleaseNoteTool

Windows 桌面工具（C# WinForms，.NET 8）：下载 GoogleSheet → 解析 Excel 中的 Release Notes → 预览/上传 Release Note 到 iOS App Store Connect。

逻辑对齐 wmtools 中的 `FuncReleaseNote.js` 与 `PageReleaseNote.vue`：

- **下载**：用 OAuth 用户凭据（`authorized_user`）调用 Drive API 把 `releaseNoteId` 对应的 GoogleSheet 导出为 `releaseNote.xlsx`
- **解析**：读取 `Release Notes` 工作表（第 3 列匹配版本号，第 1 行是语言代码，版本内容作为 What's New）和 `AppleStoreStrings` 工作表（`Language` / `Promotional Text` / `Description` 列，自动填入 iOS 本地化预览）
- **预览**：生成与 `ParseReleaseNote` 完全一致的 `<语言标签>…</语言标签>` 文本
- **上传 iOS**：
  - 推荐：App Store Connect 官方 API（ES256 JWT，API Key），按 `iosConfig.localNamesIpt / titlesIpt / descriptionsIpt` 映射本地化语言，PATCH `appStoreVersionLocalizations` 的 `promotionalText` / `description` / `whatsNew`
  - 备用：复刻网页版的“浏览器控制台脚本”（粘贴 AppStoreVersionsData JSON → 生成脚本 → 复制到 App Store Connect 网页 Console 执行）

## 运行

### 分发给他人安装 / 使用

已生成在 `dist\` 目录：

| 文件 | 用途 |
| --- | --- |
| `dist\ReleaseNoteTool-Setup-1.0.0.exe` | **安装版**：发给别人双击安装即可，内置 .NET 8 运行时（自包含单文件），对方电脑无需安装 .NET |
| `dist\ReleaseNoteTool-1.0.0-win-x64.zip` | **便携版 / 自动更新包**：解压后直接运行其中的 `ReleaseNoteTool.exe`；zip 根目录含 `ReleaseNoteTool.exe`，也可直接作为自动更新包 |

安装版说明：

- 支持 64 位 Windows 10 / 11。
- 默认安装到当前用户目录 `%LOCALAPPDATA%\Programs\ReleaseNoteTool`，无需管理员权限，也可在安装界面选择其他目录。
- 自动创建开始菜单快捷方式（`ReleaseNoteTool` 文件夹），可选创建桌面快捷方式；安装完成后可选择立即启动。
- 在 Windows **设置 → 应用 → 安装的应用**（“应用和功能”）中注册卸载入口，卸载时会关闭正在运行的程序并删除程序文件和快捷方式；**不会删除** `%APPDATA%\ReleaseNoteTool` 中的账号/配置文件。
- 程序本身的 `ReleaseNoteTool.exe` 是自包含单文件（约 66 MB，安装包约 58 MB），配置和数据仍然只写入 `%APPDATA%\ReleaseNoteTool`，因此可正常使用内置自动更新和 `C:\Program Files\` 安装场景（更新只读目录时会请求 UAC）。

重新生成安装包和便携包（版本号取自 `ReleaseNoteTool.csproj` 的 `<Version>`）：

```bat
build_dist.bat
```

或：

```bat
powershell -ExecutionPolicy Bypass -File build_dist.ps1
```

脚本会执行 `dotnet publish`（win-x64 自包含单文件）、生成 `dist\ReleaseNoteTool-<版本>-win-x64.zip`，并用 Windows 自带的 .NET Framework 4.x `csc.exe` 把 [installer/Setup.cs](installer/Setup.cs) 编译为 `dist\ReleaseNoteTool-Setup-<版本>.exe`（内嵌上述 zip）。发布新版本时先递增 `<Version>`，再执行 `build_dist.bat`。

### 开发构建

开发构建产物：`bin\Release\net8.0-windows\ReleaseNoteTool.exe`（需要 .NET 8 Windows Desktop Runtime，本机已安装）。

重新构建：

```bat
build.bat
```

或直接：

```bat
dotnet build -c Release
```

## 配置与数据位置

程序目录不再需要也不需要携带 `config` 文件夹，**程序本身不内置任何账号或 Sheet 配置**；除固定的 Google App Store API 地址外，所有账号/Sheet/文案/API Key 设置都在程序界面的 **“配置”** 页签和 **“上传 iOS”** 页签输入，并自动保存到当前用户目录 `%APPDATA%\ReleaseNoteTool\config\settings.json`，因此整个程序目录可放在 `C:\Program Files\` 等只读位置运行。

- **“配置”页签**可输入/导入：
  - **GoogleSheet 配置（下拉选择）**：本地保存多套配置，按 GoogleSheet ID 区分，每套配置可设置别名（下拉框显示为“别名 (GoogleSheet ID)”）；下拉框用于选择当前使用的配置，支持“新增配置... / 编辑配置... / 删除配置”。新增/编辑时可设置 GoogleSheet ID（或粘贴 `https://docs.google.com/spreadsheets/d/.../edit` 链接自动提取 ID）和别名。
  - **Google 账号凭据（仅支持 OAuth 用户凭据 `authorized_user`）**：
    - **OAuth 用户凭据 JSON (`authorized_user`)**：`client_id` + `client_secret` + `refresh_token`，可在“OAuth 用户凭据 (authorized_user)”中直接填写，或点 **“从 Google 凭据 JSON 导入...”** 选择如下格式文件：

      ```json
      {
        "type": "authorized_user",
        "client_id": "xxxxx.apps.googleusercontent.com",
        "client_secret": "GOCSPX-...",
        "refresh_token": "1//..."
      }
      ```

      下载时使用固定地址 `https://oauth2.googleapis.com/token` 以 `grant_type=refresh_token` 换取访问令牌（`refresh_token` 过期或被撤销时需重新生成），对应 Google 账号需要对该 GoogleSheet 有访问权限。
    - **下载方式按凭据 scope 自动选择**：
      - token 含 Drive scope（`drive` / `drive.readonly` / `drive.file`）时，用 Drive 导出接口 `https://www.googleapis.com/drive/v3/files/{fileId}/export` 导出 xlsx；
      - token 仅含 Sheets scope（`spreadsheets.readonly` / `spreadsheets`，例如只授权了 `https://www.googleapis.com/auth/spreadsheets.readonly`）时，自动改用 Google Sheets API（`https://sheets.googleapis.com/v4/spreadsheets/{fileId}/values/...`）读取所有工作表并在本地生成 xlsx，后续解析结果与 Drive 导出完全一致；
      - 若 Google Cloud 项目未启用 Google Sheets API，请在控制台启用，或重新生成带 `https://www.googleapis.com/auth/drive.readonly` scope 的 `refresh_token`。
    - 仅支持 `authorized_user` 凭据 JSON；导入 `service_account` 服务账号 JSON 会提示不支持。
  - 固定地址固定写在程序中，无需填写：`token_uri = https://oauth2.googleapis.com/token`（`authorized_user` 使用此地址）、`https://www.googleapis.com/drive/v3/files/{fileId}/export`
  - **iOS 文案配置（Promotional Text / Description）**：下载或解析本地 Excel 时，自动读取 `AppleStoreStrings` 工作表的 `Promotional Text`、`Description` 列（按 `Language` 列映射到对应 iOS 语言标签）填入“iOS 本地化预览”并保存到当前 GoogleSheet 配置；`Release Notes` 工作表当前版本的内容作为 What's New。统一在 **“iOS 本地化预览”** 页签编辑，不再提供导入 ReleaseNoteConfig.json 的入口。每套 GoogleSheet 配置分别保存自己的 Promotional Text / Description，修改单元格后自动保存到 `settings.json` 当前配置，也可点击“保存文案配置”手动保存；语言映射（`localNamesIpt`）缺失或未包含 locale 时使用内置默认映射回退（`zh-Hans → zh-CN`、`zh-Hant → zh-TW`、`ar-SA/he/hi/ms/no/uk/vi → en-US` 等）。旧版 `settings.json` 中的单个 ReleaseNoteId + iosConfig 首次加载时会自动迁移为第一套 GoogleSheet 配置。
- **“上传 iOS”页签**输入 App Store Connect API 设置（Issuer ID / Key ID / `.p8` 路径 / App ID / Bundle ID / AppStoreVersions ID）。
- 下载的 GoogleSheet 默认保存到 `%APPDATA%\ReleaseNoteTool\data\releaseNote.xlsx`。

> `%APPDATA%\ReleaseNoteTool\config\settings.json` 中的 Google 凭据字段（`GoogleClientId`、`GoogleClientSecret`、`GoogleRefreshToken`）使用 **Windows DPAPI（CurrentUser 范围）加密**保存，格式为 `dpapi:1:<Base64>`，只能由保存它的当前 Windows 用户在本机解密：
> - 旧版明文 `settings.json` 首次加载时会自动迁移为加密格式；
> - 将 `settings.json` 复制给其他 Windows 用户或其他电脑后，加密凭据无法解密，需要在“配置”页签重新填写/导入；
> - 非凭据字段（GoogleSheet 配置、iOS 文案等）仍为明文；请勿提交到公共仓库或外传。

## 自动检查更新 / 主动更新

- **更新模式**：GitHub Release。程序检查公开仓库 `Only1Star/ReleaseNote` 的所有 Release（忽略 draft），把 tag 版本号（如 `v1.0.1`）与当前程序版本比较；不会根据 commit 或改代码自动更新，**必须发布 Release**。
- **主动更新**：顶部工具栏或“配置”页签 → “软件更新”中点击 **检查更新**；发现新版本会弹出提示，可选择 **立即更新** / **稍后** / **跳过此版本**。
- **自动检查**：默认勾选“启动时自动检查更新”，程序启动后后台检查 GitHub Release；有更新时弹出提示。
- **更新提示弹窗可以关闭**：右上角关闭按钮、`Esc` 或“稍后”都会关闭弹窗（不更新）；选择“跳过此版本”后，后续自动检查不再提示该版本，但主动点击“检查更新”仍会提示。
- 更新源固定为公开仓库 `Only1Star/ReleaseNote`，界面不再提供修改入口；“配置”页签中仅保留“检查更新”按钮。检查到新版本时，弹窗中会显示可点击的 **Git 地址** 超链接，点击后在浏览器打开 `https://github.com/Only1Star/ReleaseNote`（不可编辑）。
- 当前程序版本来自 `ReleaseNoteTool.csproj` 的 `<Version>`，发布新版本时递增该值并重新构建。

### GitHub Release 约定

- **版本号**：取 Release 的 tag（去掉 `v` 前缀后按 `主.次.修订` 比较，如 `v1.0.1`）；只有大于当前程序版本才会提示更新，`draft` 会被忽略，`prerelease` 也参与比较。
- **数据来源**：读取 `https://github.com/Only1Star/ReleaseNote/releases.atom` 和 release 的 `expanded_assets` 页面，不调用 `api.github.com`，避免匿名 GitHub API 频率限制（HTTP 403 rate limit exceeded）。
- **更新说明**：使用 Release 正文（`body`，HTML 转为纯文本）。
- **更新包附件**：程序自动选择 Release 附件中的 `ReleaseNoteTool-*-win-x64.zip`（优先带 `win-x64` 的 zip，其次普通 zip，再次非 Setup 的 `ReleaseNoteTool*.exe`）；**请勿只上传 `Setup-*.exe`**，否则没有可用更新包。
- **校验**：使用 GitHub 附件的 `digest`（`sha256:...`）做 SHA256 校验；没有 digest 时跳过校验。
- 弹窗中的 Git 地址超链接可直接在浏览器打开仓库页面并手动下载 Release 附件。

### 发布新版本步骤

1. 递增 `ReleaseNoteTool.csproj` 中的 `<Version>`（例如 `1.0.1`）。
2. 执行 `build_dist.bat`，生成 `dist\ReleaseNoteTool-1.0.1-win-x64.zip` 和 Setup 安装包。
3. 在 GitHub 仓库创建 Release，tag 填 `v1.0.1`（需与程序版本一致且大于旧版本），正文填写更新说明，上传 `dist\ReleaseNoteTool-1.0.1-win-x64.zip` 作为附件（Setup 安装包可选上传）。
4. 已安装旧版本的用户启动程序或点击“检查更新”时即可发现并自动更新。

更新时程序会下载更新包到 `%APPDATA%\ReleaseNoteTool\update\`，校验后通过 PowerShell 脚本等待程序退出 → 覆盖程序目录文件 → 自动重启新版本；若程序安装在 `C:\Program Files\` 等只读目录，会请求管理员权限（UAC）。安装结果写入 `%APPDATA%\ReleaseNoteTool\update\last-update.log`。

## 使用步骤

1. 启动 `ReleaseNoteTool.exe`，在 **“配置”** 页签新增/选择 GoogleSheet 配置（下拉框按 GoogleSheet ID 区分，每个配置可设置别名，可新增/编辑/删除）并填写/导入 Google OAuth 凭据（`authorized_user` JSON），点击“保存配置”。Promotional Text / Description 可从 GoogleSheet 的 `AppleStoreStrings` 自动读取，也可在“iOS 本地化预览”页签编辑并保存到当前配置。
2. 填写版本号（如 `1.27`），点击 **下载 GoogleSheet 并解析**（也可“解析本地 Excel...”）。
3. 在 **预览文本 (Android/通用)** / **iOS 本地化预览** 页签核对解析结果。iOS 本地化预览表格中 **Promotional Text、Description 来自 `AppleStoreStrings` 工作表的同名列**，**What's New 来自 `Release Notes` 工作表当前版本内容**；三列均可直接双击单元格（或按 F2）编辑，修改内容会保留并在后续的 API 上传和“生成浏览器脚本”中使用。其中当前选中的 GoogleSheet 配置的 **Promotional Text 和 Description 修改后会自动写回 `settings.json` 中该配置的 `titlesIpt` / `descriptionsIpt` 并保存到本地**，也可点击“保存文案配置”手动保存；重新解析时会以 GoogleSheet `AppleStoreStrings` 中的非空内容覆盖对应语言标签的本地文案，重启程序后仍保留；切换“配置”页签的 GoogleSheet 下拉选择即可使用对应配置的文案。What's New 来自 GoogleSheet 版本内容，重新解析新版本时清空修改。
4. 上传 iOS（**上传 iOS (App Store Connect API)** 页签）：
   - 在 App Store Connect → 用户和访问 → 集成 → App Store Connect API 创建 Key（App Manager 及以上权限），获取 **Issuer ID**、**Key ID** 并下载 `.p8`（只可下载一次）。
   - 填写 Issuer ID、Key ID、私钥文件；填写 **App ID** 或 **Bundle ID**（按顶部版本号自动查询版本），或者直接填写 **AppStoreVersions ID**（网页流程中过滤 `AppStoreVersions` 得到的 ID）。
   - 点击 **查询版本信息** 查看匹配到的版本、状态以及每个本地化的可上传/跳过情况。
   - 点击 **上传 ReleaseNote 到 App Store**，确认后逐个本地化 PATCH 上传，结果和错误显示在表格与“日志”页签。
   - “同时更新 Promotional Text 和 Description”默认勾选（与网页版一致）；取消则仅更新 What's New。
   - 语言种类以 GoogleSheet `Release Notes` 工作表为准：App Store Connect 中不在 `Release Notes` 语言范围内的多余本地化（如 `ar-SA`、`he`、`hi`、`ms`、`no`、`uk`、`vi` 等会回退到 `en-US` 的额外语言）不会显示在“iOS 本地化预览”/上传列表中，也不会被上传。
5. 无 API Key 时可用 **生成浏览器脚本 (备用)** 页签：按“使用说明”从浏览器复制 AppStoreVersions 接口返回的 JSON，粘贴后生成脚本，复制到 App Store Connect 网页开发者工具 Console 运行。脚本生成同样提供 **“同时更新 Promotional Text 和 Description”** 勾选（默认勾选；取消勾选时脚本只包含 `whatsNew`，不会修改 Promotional Text / Description）；同样只对 `Release Notes` 中存在的语言生成脚本，多余语言直接忽略。

## 版本匹配与语言映射说明

- 版本匹配：`Release Notes` 工作表第 3 列（C 列）先做精确匹配，找不到再按包含匹配。
- App Store 版本号：支持 `1.27` 与 `1.27.0` 两种写法；界面版本号与 App Store `versionString` 精确相同（`1.2.0` 与 `1.2.0`）、去掉最后一段（`1.2` 与 `1.2.0`）以及忽略末尾 `.0` 均视为匹配。App Store Connect API 上传、按 App ID/Bundle ID 查询版本和“生成浏览器脚本”使用同一匹配规则。
- 每个 App Store 本地化 locale 通过 `localNamesIpt` 映射为语言标签（如 `zh-Hans → zh-CN`、`ar-SA → en-US`）；`localNamesIpt` 缺失或未包含该 locale 时回退到内置默认映射；仍找不到对应 ReleaseNote 的本地化会被标记并跳过，上传前确认框会列出。
- `titlesIpt` / `descriptionsIpt` 中的字面量 `\n` 在调用 API 时还原为真实换行（与网页版脚本运行时的效果一致）。

## 命令行模式（便于验证/自动化）

```bat
:: 不指定 --config 时读取界面保存的用户配置 %APPDATA%\ReleaseNoteTool\config\settings.json（自动解密 DPAPI 凭据，并使用“配置”页签当前选中的 GoogleSheet 配置）
ReleaseNoteTool.exe --cli --download --version 1.27 --out preview.txt --locales
:: 也可显式指定外部凭据配置文件（文件需自行妥善保管）
ReleaseNoteTool.exe --cli --config path\to\ReleaseNoteConfig.json --download --version 1.27 --out preview.txt --locales
ReleaseNoteTool.exe --cli --config path\to\ReleaseNoteConfig.json --file data\releaseNote.xlsx --version 1.27 --print-preview
ReleaseNoteTool.exe --cli --config path\to\ReleaseNoteConfig.json --file data\releaseNote.xlsx --version 1.27 --script-json versions.json
ReleaseNoteTool.exe --cli --asc-check --issuer <issuerId> --key-id <keyId> --key <AuthKey.p8> --app-id <appId> --version 1.27
:: 检查更新 / 下载更新包（GitHub Release 模式，固定仓库 Only1Star/ReleaseNote）
ReleaseNoteTool.exe --cli --check-update
ReleaseNoteTool.exe --cli --download-update
```

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `Program.cs` | 入口，GUI 与 `--cli` 命令行模式 |
| `MainForm.cs` | WinForms 界面 |
| `Models.cs` | ReleaseNoteConfig / IosConfig / App Store 设置模型 |
| `AppPaths.cs` | 路径管理：程序目录只读，配置/设置/下载数据位于 `%APPDATA%\ReleaseNoteTool` |
| `SettingsStorage.cs` | `settings.json` 读写；Google 凭据字段用 Windows DPAPI 加密/解密，并自动迁移旧版明文配置 |
| `GoogleDriveClient.cs` | authorized_user refresh_token 换 token；Drive export 或 Sheets API 备用下载 |
| `XlsxReader.cs` | 无第三方依赖的 xlsx 解析（zip + XML） |
| `XlsxWriter.cs` | Sheets API 备用下载路径使用的轻量 xlsx 生成器（inlineStr 单元格） |
| `ReleaseNoteParser.cs` | Release Notes / AppleStoreStrings 解析与预览生成 |
| `AppStoreConnectClient.cs` | App Store Connect API 客户端（查询版本、更新本地化） |
| `ScriptGenerator.cs` | 网页版浏览器脚本生成（备用） |
| `UpdateService.cs` | GitHub Release 检查更新（tag 版本比较、选择附件、digest 校验；兼容旧清单 JSON）、下载/解压更新包、启动覆盖安装脚本 |
| `UpdateDialog.cs` | 发现新版本的提示弹窗（立即更新 / 稍后 / 跳过此版本，可关闭） |
| `installer/Setup.cs` | 安装程序源码（.NET Framework 4.x WinForms，支持选择目录、快捷方式、卸载脚本和注册表注册） |
| `build_dist.ps1` / `build_dist.bat` | 一键生成自包含单文件、便携/更新 zip 和 Setup 安装包到 `dist\` |