# office-installer

office.onepve.com 用的「Office 一键安装」EXE 外壳。

- 界面：三个按钮（2024 / 2021 / 2019），点一下 → 确认 → 自动下载安装 → 自动激活
- 内核：微软 ODT `setup.exe` + 我们的固定 config（只装 Word / Excel / PowerPoint / Access，PIDKEY=kms.onepve.com）+ Massgrave `MAS_AIO.cmd /Z-Office`
- 不把任何二进制提交进仓库：构建时从 https://office.onepve.com/{2019,2021,2024}.zip 现取，所以包内配置永远和站上一致
- 编译：GitHub Actions windows-latest，`.NET Framework 4.8` 自带的 csc.exe（C# 5 语法），成品约 8.5MB 单文件
- 自检：`OfficeInstaller.exe /selftest <log>` 会把内嵌资源解到临时目录核对大小与内容、并尝试建出窗口

产物：Actions 的 `OfficeInstaller` artifact（`build/OfficeInstaller.exe`）。
