# Excel 十字光标

为 **Windows 桌面版 Microsoft Excel** 提供行列交叉高亮，帮助阅读宽表、定位数据。采用独立窗口绘制高亮，不修改单元格内容、填充色或条件格式。

当前版本：**0.4.1**（正式发布版）。

## 下载

在 [GitHub Releases](https://github.com/wottyup/excel-crosshair/releases/latest) 下载 `ExcelCrosshair-0.4.1-portable.zip`，解压后运行其中的 EXE，无需安装。

同时提供独立 EXE 和 `SHA256SUMS.txt` 校验文件。GitHub 自动生成的 Source code 压缩包仅包含源码。

![设置面板](docs/images/settings.png)

## 功能

- **行列高亮**：支持十字、横向、纵向，以及宽条、空心、线条样式。
- **外观调整**：WPS 风格主题色、颜色深浅阶、自定义颜色与透明度。
- **选区跟随**：单元格和区域高亮，普通框选实时预览，滚动与窗口移动跟随。
- **多工作簿**：跟随多个 Excel 窗口，共享外观设置。
- **快捷控制**：F9 全局切换、面板开关、系统托盘；设置自动保存。
- **关于窗口**：显示版本和本项目的 GitHub 地址。

## 环境要求

- Windows 和已安装的 Microsoft Excel 桌面版。
- .NET Framework 4.x。
- 从源码构建时，需要 .NET Framework C# 编译器及 `Microsoft.Office.Interop.Excel.dll`（Excel PIA）。构建脚本会优先查找本机安装的程序集。

本项目面向微软 Excel；WPS 和 Excel 网页版不在当前支持范围内。

## 构建与运行

在 Windows 命令提示符中执行：

```bat
git clone https://github.com/wottyup/excel-crosshair.git
cd excel-crosshair
build.bat
excel-crosshair-0.4.1.exe
```

如果脚本找不到 Excel PIA，可指定本机程序集路径后重试：

```bat
set "CROSSHAIR_EXCEL_PIA=C:\path\Microsoft.Office.Interop.Excel.dll"
build.bat
```

使用系统自带编译器直接构建，无需 NuGet 恢复。脚本会拒绝覆盖同名版本产物。

仓库保存源码、构建脚本和界面示例，EXE、便携压缩包及本地测试数据不直接提交到 Git。生成便携包可在 PowerShell 中运行：

```powershell
.\package.ps1
```

输出位于 `dist/`，包内包含程序和使用说明。

## 使用方法

1. 打开 Excel 工作表，再运行程序。
2. 通过面板开关或 **F9** 启停高亮。
3. 选择颜色、深浅；在“高亮设置”中调整形状、样式和高亮范围。
4. 点击“收起到托盘”后继续使用 Excel；单击托盘图标可重新打开设置。
5. 点击“关于”查看版本，或打开开源仓库。

设置和版本日志保存在 `%LOCALAPPDATA%\ExcelCrosshair\`。程序与 Excel 应以相同权限运行。

![关于窗口](docs/images/about.png)

## 开发与验证

```bat
build.bat test
```

用自己的工作簿检查“先开程序、后开表格”的启动顺序：

```bat
build.bat program-first "C:\path\test.xlsx"
```

该检查只读打开文件，并使用独立 Excel 测试进程，结束后关闭测试进程。

源码回归覆盖几何计算、选区跟随、滚动连续性、窗口层级、外观设置与读取预算。其他诊断命令见 `build.bat`；涉及真实工作簿的检查可传入自己的测试文件。

| 文件 / 目录 | 用途 |
| --- | --- |
| `CrosshairDriver.cs` | Excel 连接、位置读取与运行调度 |
| `OverlayPresenter.cs`、`NativeSelection.cs` | 原生位置跟随和高亮绘制协调 |
| `DragPreview.cs`、`ExcelReadScheduler.cs` | 框选预览与读取频率控制 |
| `SettingsWindow.cs`、`FocusOptionsWindow.cs`、`AboutWindow.cs` | 设置、样式和关于窗口 |
| `WorkbookManager.cs`、`GuiContext.cs` | 多工作簿、托盘和应用生命周期 |
| `tests/` | 回归检查与诊断工具 |
| `CHANGELOG.md` | 版本记录 |

## 当前状态

复杂合并格、冻结或拆分窗格、跨显示器 DPI，以及不同 Excel 版本、鼠标和触控板操作仍可能存在差异。自动化对齐检查不等同于所有实际操作场景的流畅度保证。

反馈问题时，建议附上程序版本、Excel 版本、缩放比例、操作方式及可复现步骤。提交日志或截图前请移除个人信息和业务数据。
