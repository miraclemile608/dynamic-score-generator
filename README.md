# 动态乐谱生成器

把 B 站动态乐谱视频，一键变成完整、可打印的 **Word（.docx）** 与 **PDF** 乐谱。

粘贴一个 B 站视频链接（或选择本地视频），程序会自动识别谱面类型、逐帧截取、无缝拼接、智能分页并排版导出。全程本地处理，视频不上传。

[![GitHub release](https://img.shields.io/github/v/release/miraclemile608/dynamic-score-generator?color=df4b26)](https://github.com/miraclemile608/dynamic-score-generator/releases)
[![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-2f6b4f)](#下载)
[![License](https://img.shields.io/badge/license-MIT-blue)](#协议)

![动态乐谱生成器](docs/assets/og.jpg)

## 下载

前往 [Releases](https://github.com/miraclemile608/dynamic-score-generator/releases/latest) 下载 `DrumScoreGenerator.exe`（Windows 10/11 64 位，单文件免安装，已内置 ffmpeg 与运行环境；下载后可按需改名为「动态乐谱生成器.exe」）。

项目官网：<https://miraclemile608.github.io/dynamic-score-generator/>

## 功能特性

- **自动识别两种动态谱面**
  - 纵向翻页 / 整页滚动（整份谱面上下滚动）；
  - 底部横向滚谱（上方演奏画面，底部谱条换行时横向滚动）。
- **只保留乐谱本体**：底部滚谱模式自动裁掉上方演奏画面，自动去除黄色高亮块和青色播放线，还原白底黑谱。
- **逐像素精确拼接**：用原始分辨率帧计算每次翻页 / 滚动的精确位移，跨页无缝对接，不重行、不漏行。
- **智能分页**：自动寻找小节线位置分页，每页内容铺满 A4 版面，小节号完整保留。
- **Word + PDF 同时导出**：输出可继续编辑的 `.docx` 和版式固定的 `.pdf`，默认以视频标题命名。
- **B 站登录高清下载**：在程序内点击「登录 B 站（高清）」打开独立浏览器窗口，扫码登录后即可下载 1080P 源视频（未登录仅 480P）。
- **本地处理**：截帧、拼接、排版全部在本机完成，视频不会上传到任何服务器。

![程序界面](docs/assets/gui.png)

## 使用方式

### 桌面小程序（推荐）

1. 双击 `DrumScoreGenerator.exe` 打开窗口；
2. 粘贴 B 站视频链接 / BV 号，或命令行 / 源码模式支持本地视频文件；
3. 选择输出目录（默认「桌面 / 动态乐谱输出」），可选择输出格式（Word + PDF / 仅 Word / 仅 PDF）；
4. 点击「开始生成 Word + PDF」，完成后点「打开输出文件夹」。

首次使用建议点「登录 B 站（高清）」，在弹出的浏览器窗口扫码登录一次，即可下载 1080P 视频（登录状态仅保存在本机）。

### 命令行（源码运行）

```bash
# 打开图形界面
python app/drumscore.py --gui

# 通过 B 站链接生成
python app/drumscore.py --url "https://www.bilibili.com/video/BV1aG4y1n7ua/" --out "D:/乐谱输出" --format both

# 使用本地视频文件（离线）
python app/drumscore.py --video "D:/video.mp4" --out "D:/乐谱输出" --name "曲名" --format pdf
```

常用参数：

| 参数 | 说明 |
|---|---|
| `--url URL` | B 站视频链接（支持完整链接、BV 号、b23.tv 短链） |
| `--video FILE` | 本地视频文件（离线模式） |
| `--out DIR` | 输出目录，默认 `桌面\动态乐谱输出` |
| `--name NAME` | 输出文件名，默认使用视频标题 |
| `--fps N` | 抽帧帧率，默认 10 |
| `--format F` | `both`（默认）、`docx`、`pdf` |
| `--login` / `--logout` | 命令行登录 / 清除已保存的 B 站登录状态 |

## 生成效果

| 底部横向滚谱（Athletics - III） | 纵向翻页（Smells Like Teen Spirit） | 整页滚动（Blue Bossa） |
|---|---|---|
| ![Athletics](docs/assets/athletics_p1.jpg) | ![Smells](docs/assets/smells_p1.jpg) | ![Blue Bossa](docs/assets/bluebossa_p1.jpg) |

## 从源码构建 exe

环境：Windows 10/11 64 位、Python 3.10+。

```powershell
cd app
pip install -r requirements.txt
# 1) 准备 ffmpeg：把 ffmpeg.exe（及同目录 DLL，如有）放入 app\ffmpeg_bin\
#    可使用 BtbN / gyan.dev 的 Windows ffmpeg 构建，或任意可用的 ffmpeg.exe
# 2) 打包
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```

生成结果位于 `app/dist/DrumScoreGenerator.exe`。打包时会把 `ffmpeg_bin` 下的 `ffmpeg.exe` 与 DLL 一并内置到 exe 中。

## 目录结构

```
.
├── app/
│   ├── drumscore.py       # 主程序（GUI + CLI + 核心算法）
│   ├── build_exe.ps1      # PyInstaller 打包脚本
│   ├── requirements.txt   # 依赖
│   ├── icon.ico / app.ico # 应用图标
│   └── app.png
├── docs/                  # 项目官网静态页面（GitHub Pages）
│   ├── index.html
│   ├── style.css
│   ├── app.js
│   └── assets/
├── README.md
├── LICENSE
└── .gitignore
```

## 工作原理（简述）

1. 用 ffmpeg 以 10fps 抽取低分辨率缩略图，判断谱面模式（纵向翻页 / 底部横向滚谱）以及每次翻页时刻；
2. 根据缩略图位移估计，在原始分辨率帧上用逐像素差分精确求得每次位移量；
3. 对每段稳定画面取多帧中值（去除高亮与光标/播放线），按位移拼接成一张完整长图；
4. 识别小节线并自动切页，按 A4 版心无损缩放排版，输出 `.docx`（python-docx）和 `.pdf`（PyMuPDF）；
5. 底部横向滚谱则裁出底部谱条，逐行拼接并切分为多段，铺满 A4 页面输出。

## 常见问题

- **没有登录 B 站能下载高清吗？** 不能，B 站未登录最高 480P。程序内点「登录 B 站（高清）」扫码登录一次即可下载 1080P，登录状态保存在 `%LOCALAPPDATA%\drumscore\bili_cookies.json`，可用 `--logout` 清除。
- **生成速度？** 一般 3–5 分钟的视频约 30–60 秒完成（取决于 CPU 和视频长度），长视频会久一些。
- **输出在哪里？** 默认在桌面「动态乐谱输出」文件夹，文件名默认是视频标题。
- **页面上的黄色高亮、播放线还在吗？** 拼接时会自动取中值/去色环，不会出现在输出乐谱里。
- **为什么页数不固定？** 每页按 A4 版心自动铺满，页数取决于乐谱总长度。

## 协议

本项目代码采用 [MIT License](LICENSE) 开源。仅供学习与个人使用，请尊重原视频创作者的版权，不要将生成的乐谱用于商业传播。

## 作者

- GitHub：[@miraclemile608](https://github.com/miraclemile608)
