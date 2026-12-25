# OneFinder — OneNote 无遗漏搜索工具

轻量级 OneNote 插件，遍历所有笔记本页面进行全文搜索，不依赖屎一样的 WSearch 索引，防止因内容未索引而造成的搜索遗漏。

A lightweight OneNote add-in that performs full-text search by traversing all pages across all notebooks, without relying on the Windows Search index, to avoid search omissions caused by unindexed content.

<img src="UI-2.png" width="300" alt="OneFinder 界面预览">
<img width="496" height="499" alt="OneFinder 界面预览" src="https://github.com/user-attachments/assets/0c78c2f1-0881-4624-8836-e165ee62f55f" />


## 安装

系统要求：

- Windows 10/11 x64
- Microsoft OneNote 或 Microsoft 365 OneNote 桌面版
- .NET 8 桌面运行时（x64）或更高版本。缺少时安装程序会提示并给出下载地址

步骤：

1. 从 [Releases](https://github.com/EthanYQ/OneFinder/releases) 下载最新的 `OneFinder-<版本>.msi`
2. 运行 msi，选择界面语言和安装目录，在弹出的管理员权限确认中选择“是”。正在运行的 OneFinder 会自动关闭

不用关闭 OneNote，也不用重启电脑：装好后直接点 OneNote 里的按钮就能用。只有卸载后没有重新打开过 OneNote、又马上重装时，安装程序会自动关闭并重新打开 OneNote。

安装日志自动保存在 `%TEMP%\MSI*.LOG`，安装出问题时可以附上最新的一份。

> **为什么需要管理员权限？** OneFinder 默认安装到 `D:\Program Files\OneFinder`（没有 D 盘时安装到用户目录）。升级时，Windows 安装服务会把旧文件临时备份到 D 盘的系统目录 `D:\Config.Msi`，没有管理员权限就无法处理这些备份，会反复弹出“错误 1926：无法设置文件安全”。管理员权限只在安装、升级和卸载时使用；OneFinder 只为当前用户安装，平时运行不需要管理员权限。

从旧版（`OneFinderSetup.exe`）升级时，建议在“设置 → 应用 → 已安装的应用”中卸载旧版 OneFinder。从 [OneFinder v2.1.0](https://github.com/EthanYQ/OneFinder/releases/tag/v2.1.0) 开始支持覆盖安装。

卸载时会一并删除 OneFinder 的设置、缓存和日志。

## 使用

1. 在 OneNote 的“开始”选项卡中找到 OneFinder，点击“全文搜索”
2. 输入关键词，停止输入后自动搜索（也可以按 Enter 或点击“搜索”），标题命中的页面排在最前，其余按最近修改排序。每个页面直接显示前几处匹配，点“还有 N 处匹配”或标题后的数字展开其余的。
3. 双击结果跳转到对应页面。

搜索框为空时点击搜索（或首次打开时），会列出最近修改的页面。

### 快捷键

| 按键                  | 作用                                               |
| --------------------- | -------------------------------------------------- |
| ↓（在搜索框中）       | 进入结果列表                                       |
| ↑（搜索框为空时）     | 列出最近的 20 条搜索；↑↓ 选择，Enter 搜索，Delete 删除 |
| → / ←（在结果列表中） | 展开 / 收起页面的其余匹配                          |
| Ctrl+↓ / Ctrl+↑       | 跳到下一个 / 上一个页面                            |
| Enter（在结果列表中） | 跳转到选中的匹配，焦点留在 OneFinder，可以继续浏览 |
| Ctrl+Enter            | 跳转并切换到 OneNote                               |
| Ctrl+F                | 回到搜索框                                         |
| Esc                   | 依次为：取消搜索 → 清空搜索框 → 关闭窗口           |

### 注意事项

- 空格分隔的多个词都出现在同一页面（含标题）才算命中；加引号的 `"..."` 按整个短语匹配，不区分大小写
- 回收站中的页面和未解锁的加密分区会被跳过；已解锁的加密分区可以搜索
- 首次搜索偏慢，之后很快：第一次要逐页读取笔记，读过的页面文本会缓存在 `%LocalAppData%\OneFinder`，之后只重新读取修改过的页面。启动后会在后台自动建立缓存，更新版本后可能需要重建一次。加密分区的内容不缓存，每次都重新读取
- 笔记本和页面越多，搜索越慢。页面量很大时，OneNote 可能会短暂卡顿：OneNote 的接口只能逐页读取页面内容，阻塞 OneNote 主进程。
- 有较大更新时，窗口右下角会显示“功能更新”，点击打开下载页面；开始搜索后当天不再显示。为此 OneFinder 大约每周访问一次 GitHub 查询最新版本号（没连上时隔天再试），不会上传笔记内容

## 从源码构建

在仓库根目录运行 `.\build.ps1`，产物为 `installer\OneFinder-<版本>.msi`。需要 Visual Studio 的 MSBuild（加载项是 .NET Framework 4.8 项目）、.NET 8 SDK，以及 WiX 7 和同版本的 UI、Netfx、Util 扩展。
