# AdSetup Desk

Windows 四平台广告与应用配置工作台。导入一份 Excel 表格，勾选需要处理的平台，AdSetup Desk 会在本机 Google Chrome 中按行执行操作，并把 ID 或配置附件写入结果表副本。支持桌面界面和命令行。

## 下载 Windows 版

[下载 Windows x64 单文件 EXE](https://github.com/Kcalb0708/AdSetup_Desk/releases/latest/download/AdSetup-Desk-Windows-x64.exe) · [查看最新发布说明](https://github.com/Kcalb0708/AdSetup_Desk/releases/latest)

下载后双击 `AdSetup-Desk-Windows-x64.exe` 即可启动。运行需要 Google Chrome 和 Microsoft Edge WebView2 Runtime。

## 支持的平台

| 平台 | 执行内容 | 结果列 |
| --- | --- | --- |
| AppsFlyer | 从应用设置读取 Dev Key，优先选择包名匹配的应用，未匹配时读取首个应用的 Dev Key | `AF识别码` |
| AppLovin MAX | 读取账号密钥，按勾选项创建广告单元 | `Apploving  SDK Key`、`Ad Review Key` 及所选广告格式的 ID |
| Google AdMob | 创建未上架的应用，以包名作为应用名称，并从列表读取 App ID | `ADMOB_APP_ID` |
| Firebase | 在目标项目注册 Android 或 iOS 应用，将 `google-services.json` 或 `GoogleService-Info.plist` 嵌入结果表 | `Ad Firebase Key`（OLE 附件） |

## 桌面端快速开始

已在 Windows 11 和 Python 3.13 上验证。桌面端需要本机安装 Google Chrome 和 Microsoft Edge WebView2 Runtime。

在项目根目录打开 PowerShell 7，从源码启动桌面程序。

```powershell
py -3.13 -m venv .venv
$python = './.venv/Scripts/python.exe'
& $python -m pip install playwright openpyxl Pillow pywebview
& $python -X utf8 ./app.py
```

1. 选择或新建一个 **Chrome 工作环境**，点击 **打开登录窗口（有头）**，登录本次要运行的平台。
2. 点击 **下载 14 列模板**，填好 Excel 后导入，指定结果表保存路径。
3. 勾选要执行的平台。运行 MAX 时选择广告格式，运行 Firebase 时填写目标项目 ID 或概览链接。Firebase 项目留空时会从首页打开第一个可见项目。
4. 在 **批量回填** 中按需填写广告变现源、隐私链接和用户条款。填写的值写入结果表每个有效行，留空保留原值。软件自动记忆这三项，点击 **清空** 可清除输入和记忆。
5. 点击 **开始申报**。界面会显示当前 Excel 行、平台和步骤。单个平台失败时，程序会记录卡点并继续剩余任务。

| 运行模式 | 使用方法 |
| --- | --- |
| 有头复用 | 保持同一工作环境的 Chrome 窗口打开，登录完成后直接开始。Chrome 弹出远程调试确认时，在窗口里允许连接。 |
| 无头静默 | 先关闭同一工作环境的可见 Chrome 窗口，再开始任务。程序自动连接无头 Chrome，任务结束后关闭浏览器。 |

工作环境保存在 `%LOCALAPPDATA%/AutoAdShenbao/profiles/<环境名>`，每个环境使用独立的 Chrome 用户数据目录。

运行 Firebase 时填写目标项目 ID 或概览链接，可以直接打开项目，适用于控制台首页未显示项目列表的情况。

## Excel 输入与结果

程序读取第一张工作表，第一行为表头。普通表格包含 `应用名`、`包名`、`渠道` 三列即可。`渠道` 使用 `android` 或 `ios`，仅运行 MAX 时也支持 `fireos`。仅运行 AdMob 时，`包名` 和 `渠道` 为必填列。

| 应用名 | 包名 | 渠道 |
| --- | --- | --- |
| Demo App | `com.example.demoapp` | `android` |

结果路径须与输入路径不同。程序保留原列和行号，按需追加结果列，每完成一个平台任务就保存结果副本。Firebase 附件可在 Windows 版 Excel 中打开。

MAX、AdMob 和 Firebase 会在当前登录账号下创建记录。任务部分完成后，先核对平台已有记录再重跑同一行。MAX 只有在每种所选格式都匹配到唯一 ID 时才会回填该行的 MAX 结果。

## 命令行

使用快速开始中创建的虚拟环境。下面的示例运行 MAX 和 AdMob，环境名为 `demo`。

```powershell
$python = './.venv/Scripts/python.exe'

# 导出模板，填写真实业务数据后再执行申报命令
& $python -X utf8 ./run_all.py --export-template './input.xlsx'

# 打开登录窗口，登录后保持窗口打开
& $python -X utf8 ./run_all.py --platforms 'applovin_max,admob' --chrome-profile demo --open

# 按行处理 MAX 和 AdMob
& $python -X utf8 ./run_all.py --platforms 'applovin_max,admob' --chrome-profile demo `
    --max-types 'REWARD,INTER' --excel './input.xlsx' --output './result.xlsx'
```

- 用 `--platforms` 指定执行的平台和顺序。可选值为 `appsflyer`、`applovin_max`、`admob`、`firebase`。
- 用 `--firebase-project` 指定 Firebase 项目 ID 或概览链接。用 `--headless` 切换到无头模式，启动前先关闭同一工作环境的可见 Chrome 窗口。
- 如果平台要求在普通 Chrome 窗口登录，可对同一环境使用 `--login`，登录后关闭窗口，再用 `--open` 进入有头复用。
- 省略 `--excel` 或 `--output` 时，程序会弹出对应的文件选择窗口。用 `--list-profiles` 查看已有工作环境，用 `--chrome-path` 指定 Chrome 安装路径。
- 运行 `& $python -X utf8 ./run_all.py --help` 查看全部参数。

## 打包 Windows 桌面版

```powershell
& $python -m pip install pyinstaller
./build_exe.ps1 -Python $python
```

脚本生成单文件 `build/四平台广告自动申报.exe`，双击即可启动。Python 运行库、Playwright 驱动和界面资源均已打入 EXE。

## 开发与测试

桌面入口在 [app.py](app.py)，批处理调度在 [runner.py](ad_shenbao/runner.py)，各平台的浏览器流程在 [platforms](ad_shenbao/platforms)，Excel 导入和结果写回在 [excel_io.py](ad_shenbao/excel_io.py)。

以下用例使用本地模拟页面，覆盖桌面初始化、MAX 与 AdMob 串联、AppsFlyer Dev Key 读取及 Firebase 附件写回。

```powershell
& $python -m playwright install chromium
& $python -X utf8 -m unittest discover -s tests -p test_stage1.py `
    -k desktop_initializes -k chained_offline -k appsflyer_settings -k firebase_android
```

分享日志、结果表或浏览器录制前，请移除 AppsFlyer Dev Key、Firebase 附件及其他账号数据。
