# office-installer

office.onepve.com 用的「Office 一键安装」EXE 外壳。

- 界面：三个按钮（2024 / 2021 / 2019），点一下 → 确认 → 自动下载安装 → 自动激活（激活时弹出黑窗口跑 `act.cmd`，能看到绿底白字的激活成功行，跑完按任意键关闭；回到窗口里状态变绿「激活成功：Office … 已经装好并激活。」）
- 图标：`assets/app.ico`（来自站点 favicon.ico，16/32/48/128 四尺寸），csc `/win32icon` 打进 EXE，窗体标题栏用 `Icon.ExtractAssociatedIcon` 取同一个图标
- 内核：微软 ODT `setup.exe` + 我们的固定 config（只装 Word / Excel / PowerPoint / Access）+ Massgrave `MAS_AIO.cmd /Z-Office`（由内嵌 `src/act.cmd` 中文外壳调起，GBK + CRLF）
- 不把任何二进制提交进仓库：构建时从 https://office.onepve.com/{2019,2021,2024}.zip 现取，所以包内配置永远和站上一致
- 编译：GitHub Actions windows-latest，`.NET Framework 4.8` 自带的 csc.exe（C# 5 语法），成品约 7.8MB 单文件
- 自检：`OfficeInstaller.exe /selftest <log>` 会把内嵌资源解到临时目录核对大小与内容、建出窗口并断言有图标
- 无界面模式：`OfficeInstaller.exe /auto <2019|2021|2024> [日志路径]`，逐步骤写日志 + `OSPP.VBS /dstatus` 输出，退出码 0/1（供自动化测试）

产物：Actions 的 `OfficeInstaller` artifact（`build/OfficeInstaller.exe` + `build/ui.png`）。
