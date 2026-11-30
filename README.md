# Office 彻底卸载工具

版本：小张同学 1.0.0

仓库：<https://gitee.com/haidong-can/hican-office-uninstaller-tool>

基于微软官方「获取帮助命令行版本（原 SaRA 企业版）」的 `OfficeScrubScenario` 方案，提供 Windows 图形界面，一键彻底删除任意版本 Office（含控制面板卸载后的残留、许可与配置）。

## 运行环境

- Windows 10 / 11（64 位），需管理员权限（UAC 弹窗点「是」）。
- 无需安装 Python 或 .NET；发布包中的 `HICAN-OfficeUninstaller.exe` 可直接运行。
- 首次运行需联网从微软官方地址下载命令行引擎（约 2.6 MB）；引擎超过 30 天会自动更新。离线时可手动下载官方 zip 并在界面中指定解压目录。
- 本项目**不随包分发微软官方二进制文件**，工具运行时从微软官方地址获取并在本地解压使用。

## 使用

1. 双击 `HICAN-OfficeUninstaller.exe`（已内置管理员权限清单，UAC 弹窗点「是」即可；也可右键 → 以管理员身份运行）。
2. 首次运行会自动从微软官方地址下载并解压命令行引擎（新版文件名为 `GetHelpCmd.exe`，旧版为 `SaRAcmd.exe`，工具自动兼容）；已存在且未过期时直接使用。
3. 启动时会自动扫描一次已安装的 Office 版本，并在下拉列表中给识别到的版本标注 `[已安装]`；也可点「重新检测」随时刷新。
4. 在「卸载范围」中选择：
   - **全部版本（All，一键彻底卸载）**：一次清除 M365 / 2024 / 2021 / 2019 / 2016 / 2013 / 2010 / 2007 等所有版本；
   - **仅卸载 Office xxxx / Microsoft 365**：定向卸载单一版本（带 `[已安装]` 的是启动时检测到的版本）。
5. 点击「一键彻底卸载」，确认后等待执行完成；按提示重启电脑完成剩余清理。

界面还提供「关闭正在运行的 Office 进程」按钮（强制关闭可能导致未保存内容丢失，请先保存文件）和实时日志窗口。所有运行日志保存在 `logs/` 目录。

## 官方命令对应关系

| 界面选择 | 实际命令 |
| --- | --- |
| 全部版本 | `GetHelpCmd.exe -S OfficeScrubScenario -AcceptEula -OfficeVersion All` |
| 指定版本 | `GetHelpCmd.exe -S OfficeScrubScenario -AcceptEula -OfficeVersion <M365\|2024\|2021\|2019\|2016\|2013\|2010\|2007>` |

若本机是旧版引擎（只有 `SaRAcmd.exe`），工具会自动改用该文件名，命令参数一致。

参考文档：
- <https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/admin/miscellaneous/assistant-office-uninstall>（当前：获取帮助命令行版）
- <https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/miscellaneous/assistant-office-uninstall>（原 SaRA 版）
- <https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/miscellaneous/sara-command-line-version>

## 注意事项

- 卸载不可撤销，执行前请备份重要文件和许可证信息。
- 微软规定命令行引擎每个版本自生成之日起 **90 天后失效**；本工具下载超过 30 天会提示更新。请保持联网，或点击「下载 / 更新 SaRA 引擎」。
- 若自动下载失败（网络问题），请在浏览器打开 <https://aka.ms/SaRA_EnterpriseVersionFiles> 手动下载 zip，解压后点击「选择本地 SaRA 目录…」指定包含 `GetHelpCmd.exe` 或 `SaRAcmd.exe` 的文件夹。
- 若返回退出码 09（卸载失败），建议使用完整版「获取帮助」（<https://aka.ms/SaRA_Home>）并查看 `logs/` 中的日志。
- 常见退出码：`00` 成功；`06` Office 进程仍在运行；`08` 多版本未指定；`10` 非管理员；`66/67/68/-07` 版本不匹配或无效；`09` 卸载失败。

## 发布包文件

- `HICAN-OfficeUninstaller.exe`：成品程序（单文件，无需安装 Python）
- `README.md`：本说明
- `LICENSE`：MIT 许可证
- `THIRD_PARTY_NOTICES.md`：第三方组件声明
- `office_uninstaller.py`、`build.bat`、`requirements.txt`：源码与重新构建脚本
- `SaRA/` 目录及微软二进制**不在发布包内**，由程序运行时从微软官方地址下载

`logs/` 目录由程序在运行时自动创建，用于保存日志。

## 源码与重新构建

双击 `build.bat` 可重新生成 `HICAN-OfficeUninstaller.exe`（需 Python 3.9+；首次运行会自动安装 PyInstaller 到 `.buildtools/`）。

## 法律与商标声明

- 本项目非 Microsoft 官方产品，未获 Microsoft 赞助或背书；Microsoft、Microsoft 365、SaRA、Get Help 等商标归 Microsoft Corporation 所有。
- 本项目不分发 Microsoft 官方引擎二进制；工具运行时从 Microsoft 官方地址下载，使用时应遵守 Microsoft 相关许可条款。
- 本项目采用 MIT 许可证，详见 `LICENSE`；随 EXE 打包的第三方组件声明见 `THIRD_PARTY_NOTICES.md`。
- 请仅在自己拥有或已获明确授权的设备上使用；卸载操作不可撤销。
