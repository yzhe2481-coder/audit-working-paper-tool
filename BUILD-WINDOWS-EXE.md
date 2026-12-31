# 在 Windows 上做出 exe（两种办法）

> ⚠️ **v1.0.8 新版 exe 尚未发布**：界面已改用 CustomTkinter 重做（见下），
> 但 GitHub Actions 的构建流程文件（`.github/workflows/build-windows.yml`）
> 需要加一行 `--collect-all customtkinter` 才能把新界面打进 exe。
> Muse 的 GitHub 令牌没有改 workflow 文件的权限，**必须由你在浏览器里
> 把下面“新版 workflow 全文”粘贴进仓库的 workflow 文件并保存**，
> 推送后 Actions 会自动构建并发布新版 exe（约 2–4 分钟）。
> 在这之前，旧版 v1.0.7 的 exe（`审计底稿工具-windows.zip` 里的）仍可正常使用；
> 本包（`审计底稿工具.zip`）是源码包，还没有新版 exe。

## 第一步：把新版 workflow 粘贴进仓库（必须做，否则新 exe 构建失败）

1. 打开 https://github.com/yzhe2481-coder/audit-working-paper-tool/blob/main/.github/workflows/build-windows.yml
2. 点右上角铅笔图标（Edit this file）。
3. **全选删除旧内容，粘贴下面整段 YAML**（只改了两行：pip install 加了
   `customtkinter`，pyinstaller 加了 `--collect-all customtkinter`，其余不变）。
4. 点 Commit changes。推送后 Actions 自动跑，跑完在 Releases 里下载新 exe。

### 新版 workflow 全文（从 `name:` 起完整复制）

```yaml
name: Build Windows exe
on:
  push:
    branches: [main]
  workflow_dispatch:
permissions:
  contents: write
jobs:
  build:
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
      - run: pip install pyinstaller openpyxl customtkinter
      - run: pyinstaller --onefile --windowed --name "审计底稿工具" --add-data "templates;templates" --collect-all customtkinter audit_tool_gui.py
      - name: Publish exe as release
        uses: softprops/action-gh-release@v2
        with:
          tag_name: v1.0.${{ github.run_number }}
          name: Windows exe build ${{ github.run_number }}
          files: dist/审计底稿工具.exe
```

## 办法一：本机打包（最快，5 分钟）

1. Windows 电脑装 Python 3（python.org，安装时勾选 Add Python to PATH）。
2. 解压本包，双击 `build_exe.bat`，等几分钟（它会自动装 PyInstaller、
   openpyxl 和 customtkinter，并用 `--collect-all customtkinter` 打包）。
3. 成品在 `dist\审计底稿工具.exe`，把它和 `templates` 文件夹放一起，双击即用。

## 办法二：GitHub Actions 云端打包（不用装 Python）

做完上面“第一步”粘贴新版 workflow 后：

1. 把本包里的这些文件传到仓库（网页点 Add file → Upload files，直接拖进去）：
   `audit_pilot_fill.py`、`audit_tool_gui.py`、`README.md`、`核验报告.md`、
   `audit_gui.bat`、`audit_fill.bat`、`audit_fill_batch.bat`、`build_exe.bat`、
   以及 `.github/workflows/build-windows.yml`（注意：不要传 `templates/` 文件夹和压缩包，
   模板是二进制文件，网页上传 86 个很慢，而且构建不需要它们）。
   传完点 Commit changes。
2. 上传会自动触发构建：点仓库顶部的 Actions，看 "Build Windows exe" 跑完（约 2–4 分钟）。
3. 构建成功后点仓库右侧 Releases → 下载 `审计底稿工具.exe`。
4. 把 exe 和本包里的 `templates` 文件夹放进同一个文件夹，双击 exe 即用。
   （exe 会先在自己所在文件夹找 templates，找不到才报错。）

## v1.0.8 界面改版（2026-12-31）

- 界面改用 CustomTkinter 重做：原生圆角控件（圆角按钮/输入框/复选框/
  进度条/滚动清单），不再手绘复选框、不再拦截滚轮；配色收敛为
  浅灰冷色底 + 白卡 + 现代蓝主色，选中卡片浅蓝底 + 蓝边。
- 单家/批量切换改成两个圆角按钮拼成的分段切换（选中段蓝底白字）。
- 功能全部不变：单家/批量、文件选择、7 组 86 个模板勾选（4 个手工模板
  不可选）、搜索过滤、分组收起/展开、勾选记忆、后台线程 + 进度条、
  run.log、settings.json。
- 打包注意：PyInstaller 必须加 `--collect-all customtkinter`，否则 exe
  启动时找不到 CustomTkinter 的主题资源。本机 `build_exe.bat` 和云端
  workflow 都已加上。

## 常见问题

- Actions 报错 `softprops/action-gh-release` 权限不足：仓库 Settings →
  Actions → General → Workflow permissions 选 Read and write permissions，
  再重新跑一次。
- Actions 报错找不到 customtkinter / exe 启动闪退报 `ModuleNotFoundError:
  customtkinter`：workflow 还是旧版，没加 `--collect-all customtkinter`，
  按上面“第一步”重新粘贴新版 workflow。
- exe 双击闪退：确认 `templates` 文件夹和 exe 在同一目录；或用命令行跑
  `审计底稿工具.exe` 看报错。
- 杀毒软件误报：PyInstaller 打包的程序偶尔被误报，点“仍要运行”即可。
