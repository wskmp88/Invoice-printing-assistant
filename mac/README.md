# macOS 版说明（给维护者）

Mac 版和 Windows 版是**同一份源码** `mac/src/invoice_printer.py`（与主目录的
`invoice_printer.py` 保持完全一致），差异都用 `IS_MAC` 分流。本文档只讲 Mac 特有的部分。

## 怎么打包

仓库 **Actions → build-mac → Run workflow**。跑完后在 Release `mac-latest` 下载：

| 文件 | 给谁用 |
|---|---|
| `fapiao-assistant-mac-arm64.dmg` | Apple 芯片（M1/M2/M3/M4） |
| `fapiao-assistant-mac-x64.dmg` | Intel 处理器 |

这台机器是 Windows，打不了 Mac 包，所以整个构建在 GitHub 的 macOS 机器上完成，
**打完包会在这台 Mac 上真实运行一遍自检，全部通过才发布**（见下文）。

> runner 标签只能用 `macos-15` / `macos-15-intel`。`macos-13` 已经下线，
> 用了会一直排队、等不到机器（2026-10-16 那三次构建就是因此被取消的）。

## Mac 特有的三块

### 1. 购买方识别：`src/ocr_lines.m`

Windows 用系统自带的 Windows.Media.Ocr；macOS 没有它，改用系统自带的
**Vision 框架**（「实况文本」用的那套引擎）。`ocr_lines.m` 是一个约 120 行的
Objective-C 小工具，打包时用 `xcrun clang` 编译，塞进 `.app`：

- 离线、不需要联网，不依赖任何第三方库
- 输出与 Windows OCR 同构的 JSON（`t/x/y/w/h`），所以**提取购买方的逻辑两边共用**
- 需要 macOS 13+（更早的系统不支持中文识别，工具用退出码 5 报告，程序按「无 OCR」处理）

### 2. 中文字体：`assets/NotoSansSC-Regular.otf`

`get_font()` 原来只找 Windows 的微软雅黑，Mac 上找不到就退回 PIL 默认字体，
打印出来的「名称/用途/金额/购买方」标签全是方框。现在内置一份开源的
Noto Sans SC（SIL OFL 授权，见同目录 `LICENSE-NotoSansSC.txt`），并加了一道
「画得出汉字、且不是占位框」的检查（`_font_ok`），任何字体要先过这道检查才会被采用。

### 3. 打印：CUPS

`lp` / `lpstat` / `lpoptions`。与原来相比：命令用绝对路径（图形界面程序的 PATH
可能不含 `/usr/bin`）、打印机名带空格也能解析、发任务前先查打印机是否支持双面
（不支持就不发 `sides` 选项并提示用户）、打印机拒收附加选项时去掉选项重发一次。

**CUPS 的输出会跟着系统语言变，不能按提示文字去解析。** `lpstat -p` 英文是
`printer XXX is idle. …`，而中文系统的 Mac 上是「打印机XXX闲置，启用时间始于…」（macOS 15
实测；上游语言包里是「打印机 XXX 目前空闲。…」——措辞随系统版本变，名称前后连空格都没有）。
v4.3 及以前只认英文行首，中文用户的打印机列表永远是空的（2026-12-30 在同事的 Intel Mac 上
暴露；打包机是英文系统，所以流水线一直是绿的）。现在的做法：

- 首选 `lpstat -e`：只输出队列名，没有提示文字，不受语言影响；
- 兜底 `lpstat -p`，并把子进程环境设成 `SOFTWARE=… LANG=C` 强制英文
  （CUPS 要**同时**看到 `SOFTWARE` 和 `LANG` 才采用 `LANG`，否则取用户的系统语言）；
- 一台都没找到时写《打印机诊断日志.txt》（`~/Library/Application Support/发票打印助手/`），
  里面有这两条命令的原始输出。

以后要解析 macOS 系统命令的输出，先确认它会不会被本地化。

## 每次打包自动跑的检查

| 检查 | 在哪跑 | 测什么 |
|---|---|---|
| `tests/test_headless.py` | 打包前 | 购买方提取、Excel/WPS 图片提取、排版与隔离、字体 |
| `tests/test_mac_printers.py` | 打包前 | 打印机枚举：中文 / 英文 / 没有队列 / 命令异常等各种输出（模拟） |
| `tests/test_headless.py --ocr-bin …` | 打包前 | 用夹具发票实测 Vision OCR → 购买方全链路 |
| `<App> --selftest` | 打包后 | 包内的依赖、模板、中文字体、OCR 工具是否真的能用 |
| 中文环境下列打印机 | 打包后 | 把 CUPS 切到中文：复现旧版一台都列不出，确认新版（源码和打好的 App）都能列出测试队列 |
| `<App> --smoke` | 打包后 | 真实启动界面走一遍：导入 → 识别 → 排版 → 预览/旋转 → 导出 PDF → 打印机列表里有测试队列 → 向虚拟打印机出单 |

夹具在 `tests/fixtures/`，全部是程序画的假发票（`python tests/make_fixtures.py` 重新生成），
**不含任何真实报销数据**——仓库是公开的，不要把真实发票放进来。

## 远程排查用得上的命令

在用户 Mac 的「终端」里执行（路径按实际安装位置）：

```bash
# 看依赖 / 字体 / OCR / 打印机是否正常，结果写在临时目录的《发票打印助手_自检.txt》
"/Applications/发票打印助手.app/Contents/MacOS/发票打印助手" --selftest

# 打印机列表是空的: 先看这台 Mac 自己有没有打印机(没有输出 = 还没添加, 去系统设置里加)
lpstat -p

# 某张发票识别不出购买方时：输出逐行 OCR 结果到图片旁边的《xxx.ocr.txt》
"/Applications/发票打印助手.app/Contents/MacOS/发票打印助手" --ocr-debug /路径/发票.png
```

`--ocr-debug` 的结果能分清是「OCR 没读对」还是「提取规则没覆盖到」。
找不到打印机时程序会写《打印机诊断日志.txt》，在
`~/Library/Application Support/发票打印助手/` 里。

## 已知限制

- **没有苹果开发者证书**：用户首次打开要手动放行一次（见 `dmg/使用说明.txt`）。
  要彻底免掉这一步需要加入 Apple Developer Program 并做签名 + 公证。
- **不支持** `.xls` 自动转换、Ctrl+V 粘贴导入。
- **手机拍照的发票**识别率取决于 OCR 对照片的容忍度；识别不出的会标「开票主体读取失败」，
  双击列表行手动指定即可。
- 自动化测试用的是程序画的发票。**真实报销单的效果需要在一台真 Mac 上用真实文件试一次**，
  尤其是打印（流水线里的打印测试出不了纸）。
