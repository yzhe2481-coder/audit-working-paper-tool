# 在 Windows 上做出 exe（两种办法）

## 办法一：本机打包（最快，5 分钟）

1. Windows 电脑装 Python 3（python.org，安装时勾选 Add Python to PATH）。
2. 解压本包，双击 `build_exe.bat`，等几分钟。
3. 成品在 `dist\审计底稿工具.exe`，把它和 `templates` 文件夹放一起，双击即用。

## 办法二：GitHub Actions 云端打包（不用装 Python）

为什么需要这一步：Muse 的 GitHub 连接用的是 GitHub App 令牌，
按 GitHub 规则它不能直接新建仓库，所以仓库要你亲手建一个（1 分钟），
之后上传、构建、下载都可以自动完成。

1. 打开 https://github.com/new ，仓库名填 `audit-working-paper-tool`，
   选 Public（构建产物要公开下载；仓库里只有程序代码，不含底稿模板和任何客户数据），
   不要勾选 Add a README，直接 Create repository。
2. 把本包里的这些文件传到仓库（网页点 Add file → Upload files，直接拖进去）：
   `audit_pilot_fill.py`、`audit_tool_gui.py`、`README.md`、`核验报告.md`、
   `audit_gui.bat`、`audit_fill.bat`、`audit_fill_batch.bat`、`build_exe.bat`、
   以及 `.github/workflows/build-windows.yml`（注意：不要传 `templates/` 文件夹和压缩包，
   模板是二进制文件，网页上传 86 个很慢，而且构建不需要它们）。
   传完点 Commit changes。
3. 上传会自动触发构建：点仓库顶部的 Actions，看 "Build Windows exe" 跑完（约 2–4 分钟）。
4. 构建成功后点仓库右侧 Releases → 下载 `审计底稿工具.exe`。
5. 把 exe 和本包里的 `templates` 文件夹放进同一个文件夹，双击 exe 即用。
   （exe 会先在自己所在文件夹找 templates，找不到才报错。）

## 常见问题

- Actions 报错 `softprops/action-gh-release` 权限不足：仓库 Settings → Actions →
  General → Workflow permissions 选 Read and write permissions，再重新跑一次。
- exe 双击闪退：确认 `templates` 文件夹和 exe 在同一目录；或用命令行跑
  `审计底稿工具.exe` 看报错。
- 杀毒软件误报：PyInstaller 打包的程序偶尔被误报，点“仍要运行”即可。
