# LTZ 片库管理 — AI 使用 / 开发说明书（v1.6.0）

> 面向：接手这个项目 / 这份发布包的 **AI 助手** 或开发者。
> 目标：只看这一个文件 + `源码/`，就能**运行、使用、修改、重新打包**，不需要作者本机的任何东西。
> 普通用户看 `说明书.md`；本次升级看 `升级概要.md`；完整历史看 `更新日志.md`。

---

## 0. 给 AI 的快速指引（先看这 5 条）

1. **包是自包含的**：运行只需要 `LTZ片库管理.exe` + `数据/` + `封面缓存/`；改代码只需要 `源码/`。不需要 Python 环境也能用 exe。
2. **不要假设作者机器上的路径或脚本**：文中提到的维护脚本（抓 javdb、听译、打包等）是作者侧工具，**不在包里**；包内可以运行的只有 `源码/` 和 exe。
3. **路径一律用相对发布包根目录的写法**：`数据/…`、`封面缓存/…`、`源码/…`；不要写死任何人的盘符/用户名。
4. **数据文件**：`数据/LTX3160+LTZ_合并.xlsx`（5900+ 部作品，Excel 结构见第 4 节）；`数据/javdb_dates.json`（发行日期缓存）；`封面缓存/番号.jpg`（封面）。
5. **要改功能**：先看第 5 节源码结构 → 第 7 节「常见改动任务」→ 第 8 节重新打包；改完建议跑 `python main.py`（或重新打包 exe）冒烟验证。

**典型请求 → 去哪里改**

| 用户/AI 想做的事 | 看本文 | 改哪里 |
|---|---|---|
| 运行/使用程序 | 第 2、3 节 | 不用改 |
| 改抽签顺序、条件抽签三格 | 第 7 节 | `源码/app/draw.py` / `slot.py` |
| 改按钮/标记/撤销 | 第 7 节 | `actions.py` + `ui.py` + `draw.py` |
| 改数据列/字段 | 第 4、7 节 | `config.py COLS` + 读写逻辑 |
| 加数据/补封面 | 第 4、11 节 | 改 Excel/封面目录即可，程序自动读 |
| 重新打包 exe / 发整合包 | 第 8、9 节 | `源码/` + 打包清单 |
| 怎么升级到新版 | 第 9 节、`升级概要.md` | 解压覆盖 |

---

## 1. 这是什么

Windows 桌面小工具（Python + Tkinter，单文件 exe 双击即用），直接用 Excel 当数据库管理片库：

- 搜索 / 筛选（全部、未下载、已下载、喜欢、失效）
- 标记：整部或单个链接版本的「已下载 / 喜欢 / 失效」，评分、备注
- 多版本链接（每部最多 5 个版本，主表 F 列下拉 + 复制链接）
- 随机抽签（🎲）：按 **时间 → 女优 → 番号** 分层加权，每部等概率
- 条件抽签（🎰 老虎机）：**时间 / 片商 / 番号** 三格，拉杆 + 音效 + 结果停留 2.2 秒
- 封面（离线 `封面缓存/`；本地没有时联网补抓）、发行日期、片商、撤销、更新检查、更新日志

- 版本：`APP_VERSION = "1.6.0"`（`源码/app/config.py`）
- exe：`LTZ片库管理.exe`（Windows 10/11 64 位）
- 本包数据：**5912 部**作品，**5912 张封面**（离线可用）

---

## 2. 发布包里有什么

```
（发布包根目录，以下路径都相对于它）
├─ LTZ片库管理.exe          主程序（双击运行，无需安装）
├─ 数据/
│  ├─ LTX3160+LTZ_合并.xlsx  片库数据（5912 部，含链接选项；喜欢/已下载已清空）
│  └─ javdb_dates.json       发行日期缓存（可选，程序没有也能跑）
├─ 封面缓存/                 封面：5912 张（200px 宽缩略图）+ 说明.txt
├─ 源码/                     完整可改源码
│  ├─ main.py                入口
│  ├─ app/                   config/store/dates/actions/ui/draw/slot/sound/app
│  ├─ sounds/                音效 wav
│  ├─ README.md              项目说明
│  └─ AI说明书.md            本文件（源码里也放一份，方便对照代码）
├─ 升级概要.md               本次升级要点 + 覆盖升级步骤（先看这个）
├─ 说明书.md                 用户手册
├─ 更新日志.md               完整版本历史
├─ AI说明书.md               本文件（包根目录一份）
└─ 更新发布示例/update.json  在线更新清单示例（可选）
```

**不会在包里的**：`config.json`、`slot_sound.json`（它们是你本机运行时自动生成的配置，升级时保留你自己的）。

---

## 3. 怎么运行

**用 exe（推荐）**
1. 解压整个包到任意目录（不要只拖 exe 出来）
2. 双击 `LTZ片库管理.exe`
3. **首次运行**：程序会自动用 `数据/LTX3160+LTZ_合并.xlsx`（没有 config.json 也不用选）；如果 xlsx 不在这里，才会弹窗让你选一次
4. 选过 Excel 后，路径写到 **exe 同目录的 `config.json`**，下次自动记住；想换数据点左下角「📂 选择 Excel」即可，**不用每次打开都选**
5. 封面：程序自动用 exe 同目录的 `封面缓存/`（里面已有全部封面，**不需要联网**）

**用源码**
```
cd 源码
python main.py
```
依赖：Python 3.10+、tkinter（Python 自带）、openpyxl、Pillow（封面用）。`sounds/` 需与源码在一起。

**常见目录解析顺序**（`app/config.py`）
- Excel：`config.json` 的 `xlsx` → exe 同目录 `数据/LTX3160+LTZ_合并.xlsx` → exe 同目录 `LTX3160+LTZ_合并.xlsx` → 否则提示选择（选择后写入 exe 同目录 `config.json`）
- 封面目录：`config.json` 的 `cover_dir` → Excel 同目录 `封面缓存/` → exe 同目录 `封面缓存/` → **从同目录 zip 里的 `封面缓存/` 自动提取** → 默认路径
- 日期缓存：Excel 同目录 `javdb_dates.json`
- 音效开关：exe 同目录 `slot_sound.json`（`{"enabled": true}`）

> 注意：程序里有作者机器的默认路径常量（如默认 Excel/封面/代理），在你机器上不存在时不会影响使用——首次会提示选择 Excel；封面优先读包内 `封面缓存/`。

---

## 4. 数据格式（程序只认这种结构）

### 4.1 主表 `ltx-文库`（列 A–T）

| 列 | 名称 | 说明 |
|---|---|---|
| A | 番号 | 唯一键，如 `SSIS-001` |
| B | 标题 | 日文标题（只读展示） |
| C | 女优 | `日文(中文)`，多个用 `/` 分隔 |
| D | 分类 | 中文标签，用 `/` 分隔 |
| E | 文件大小GB | 数字 |
| F | 链接 | 单链接=原始 ed2k/magnet；多链接=选项标签（下拉） |
| G | 字幕链接 | 文本（仅展示/记录） |
| H/I | 封面/旧字段 | 旧字段，可空 |
| K | 已下载 | `是` / `否`（可改） |
| L | 喜欢 | `是` / `否`（可改） |
| M | 链接状态 | `正常` / `失效`（可改；失效不参与抽签） |
| N | 随机签 | `=RAND()` 公式（可空） |
| O | 抽签辅助 | 公式（可空） |
| P | 评分(大众) | 数字 0–5 |
| Q | 评价备注 | 文本 |
| R | JavDB链接 | 详情页 URL（封面抓取用 `/v/xxxx` 段） |
| S | 星级 | 如 `★★★★☆` |
| T | 片商 | 文本（条件抽签用；空=未知片商） |

- 自动筛选范围：`A1:T`；有 2 个左右空行是历史遗留，统计作品用「唯一番号」而不是行数。
- F 列的值必须匹配 `链接选项` 里对应标签（或原始单链接），否则下拉/复制会异常。

### 4.2 `链接选项` 表（每部最多 5 个版本）

从 B 列开始，每组 5 列：
`B 标签1  C 链接1  D 已下载  E 喜欢  F 状态`
`G 标签2  H 链接2  I 已下载  J 喜欢  K 状态` … 到第 5 组（第 5 组在 W/X/Y/Z/AA 附近，以实际表头为准；**标签/链接/已下载/喜欢/状态**顺序固定）。

标签约定：
- ed2k：`ed2k｜LTX·修复 9.9G`、`ed2k｜链接`
- 磁力：`磁力｜LTX磁力`、`磁力｜LTX磁力2`…、`磁力｜链接`
- 版本状态 `失效` 的版本在抽签里跳过；整部 `M=失效` 时整部跳过

### 4.3 封面

- 路径：`封面缓存/<番号大写>.jpg`，例如 `封面缓存/SSIS-001.jpg`
- 打包版是 **200px 宽 JPEG 缩略图**（体积小，已放进压缩包的 `封面缓存/`）；大图查看时由程序按窗口等比缩放放大（Lanczos），清晰度受 200px 原图限制；想更清晰可把更大的同名 jpg 覆盖到 `封面缓存/`。本地没有时会用 R 列里的 JavDB 详情页 `/v/<vid>` 拼封面地址联网补抓
- 若 `封面缓存/` 文件夹不存在：`config.resolve_cover_dir` 会自动在 Excel 同目录 / exe 同目录找 `*.zip`，找到含 `封面缓存/*.jpg` 的 zip 后自动解压到同目录 `封面缓存/`（实现 `_find_cover_zip` / `_extract_cover_zip`）（`https://c0.jdbstatic.com/covers/<vid前2位小写>/<vid>.jpg`），成功后写回缓存
- 封面文件夹可以整体拷走/替换；只要放在 Excel 同目录或 exe 同目录的 `封面缓存/` 即可

### 4.4 发行日期

`javdb_dates.json`：`{"番号": "YYYY-MM-DD", ...}`。缺失时选中/抽到会按 R 列详情页联网抓（约 1 秒，带代理回退）。

---

## 5. 源码结构

```
源码/
├─ main.py              入口：创建 Tk root 并启动 App
├─ README.md            项目说明
├─ AI说明书.md          本文件
├─ app/
│  ├─ config.py         APP_VERSION、列映射 COLS、config.json / 封面目录解析、app_base()
│  ├─ store.py          Excel 读写 / 1.8s 防抖保存 / 自动重载 / 记录 / 选择文件
│  ├─ dates.py          发行日期缓存、按需抓 javdb 详情、时间分层 _era_label、抽签行文本 _draw_text
│  ├─ actions.py        确认框、标记已下载/喜欢/失效、评分、撤销、复制链接/番号、更新链接
│  ├─ ui.py             主界面：布局、搜索/筛选、右侧详情、封面、更新检查、更新日志、条件条
│  ├─ draw.py           随机抽签窗口
│  ├─ slot.py           条件抽签（老虎机）：三格、拉杆、滚轮、音效、结果停留、跳主界面筛选
│  ├─ sound.py          音效：Windows MCI 多路播放，winsound 回退；slot_sound.json 开关
│  └─ app.py            App = StoreMixin + DatesMixin + ActionsMixin + UiMainMixin + DrawMixin + SlotMixin
└─ sounds/              grab.wav / lever.wav / spin.wav / stop.wav / win.wav
```

**关键状态与函数（改之前先读）**

| 模块 | 关键点 |
|---|---|
| `store.py` | `reload()` 读 Excel（行 dict 含 code/title/actress/genre/down/like/status/rating/stars/jdb/link/maker/remark）；`_saver` 1.8 秒防抖写回；`_watch_excel` 外部改动 4 秒重载；`reload_rows()` 按搜索/筛选/时间段/`_slot_filter` 重建列表（最多显示 500 条）；**搜索/时间段**：`_search_tokens`、`_match_token`（字段前缀 & 多词 AND）、`_pass_query`、`_date_bound`、`_date_range`、`_pass_date`；`record()` 撤销栈（最多 200 步） |
| `dates.py` | `_era_label`：`≤2020 怀旧`、`2021–2024 经典`、`2025+ 现代`；`_draw_text` 抽签行（番号+日期+标题/时间+女优）；`_proxy()` 读 config 的 `proxy`，默认 `http://127.0.0.1:7897` |
| `draw.py` | `draw(n)` 随机抽签：池 = 当前搜索/筛选、排除已下载/失效；`pick_hierarchical` 按 `时间→女优→番号` 分层（每层按作品数加权）；每行封面优先本地 `封面缓存`，没有则联网补抓（`_draw_fetch_cover`，代理失败直连） |
| `slot.py` | `slot_machine()`：`SLOT_CATS=["时间","片商","番号"]`；`_slot_plan` 分层抽（时间→厂牌→番号）；`stop_times=[0.75,1.2,1.65]`；`finish(..., reveal=True)` 显示结果并停 `win.after(2200)` 后 `_jump_to_main`；`_slot_show_in_main` 设 `_slot_filter=[(时间,..),(片商,..)]` 并选中番号；`state["busy"]` 防重复拉杆 |
| `slot.py` 拉杆 | Canvas 120×300，`PIVOT=(60,244)`、`REST_Y=86`、`FULL_Y=262`；`handle_pos(angle)` 把 0–90° 映射拉动 0–100%；松手 `pulled>=30` 触发；`drag_off` 防跳变；弹回每帧 -18 |
| `sound.py` | `SlotSound.play(name)`；触发链：`grab`→`lever`→`spin`→`stop`×3→`win`；MCI waveaudio **不支持 setaudio 音量**（err 261），音量只能改 wav 电平；开关记忆 `slot_sound.json` |
| `config.py` | `COLS` 列映射；`load_conf()`；`resolve_cover_dir(xlsx)`；`app_base()` 冻结后=exe 目录 |
| `ui.py` | 主界面：`_build_ui` 布局；`THEMES` 主题色 + `_toggle_theme`/`_rebuild_ui`；视图 `_set_view`/`_apply_view`；**封面墙** `_make_card`（卡片）/`_poster_photo`/`_render_poster`；**分页** `_render_pager`/`_goto_page`（`page_size=60`）；左侧快捷 `_open_picker`（女优/片商/分类选择）/`_quick_rating`；排序 `_cycle_sort`/`_sort_by`；右键 `_popup_menu`/`_tree_context`；隐私 `_toggle_privacy`（模糊封面）；`load_cover`/`_show_local_cover`/`_fetch_cover` 封面加载；`_show_cover_viewer` 大图查看器；`on_select` 详情与按钮状态 |

---

## 6. 功能规则速览

- **搜索**：忽略空格/`-`/`_`/大小写，支持中文、日文（汉字/假名）、英文数字（`_norm` 保留汉字假名）；**空格分隔多个词 = 同时满足（AND）**；默认在所有字段（番号、标题、女优、分类、片商、发行日期、状态、评分、备注）中查找
- **搜索字段前缀**：`女优:三上`、`演员:xxx`、`片商:MOODYZ`、`分类:巨乳`、`年:2024`、`日期:2024-05`、`状态:失效`、`评分:>=4.5`、`番号:SSIS`、`标题:xxx`、`备注:xxx`；如 `女优:三上 年:2024`
- **时间段筛选（左侧栏）**：`起` / `止` 填 `2024`（整年）/ `2024-05`（整月）/ `2024-05-03`（整日）；快捷按钮 `≤2020`、`21-24`、`25+`、`应用`、`清除`；与搜索、筛选按钮、条件抽签条件**同时生效（AND）**；设了时间段时，没有发行日期的作品会被排除
- **抽签池同步**：随机抽签（draw）与条件抽签（slot）都使用 `_pass_query` + `_pass_date`，即跟随当前搜索词与时间段
- **界面（v1.5.8 起，v1.5.9 布局调整）**：默认**封面墙**（4 列卡片：封面 126×78、番号/★评分/标题/女优·日期/徽章；1240×800 默认窗口 **每屏 4×4=16 部**，每页仍 60 部可滚动/翻页；右侧详情宽 252）；顶栏可切「☰ 列表」；**深色/浅色主题**一键切换（记住）；**🙈 隐私模式**模糊封面；**排序** 默认/日期↓/评分↓/番号↑；**右键菜单**（看大图/复制番号/复制链接/标记）；**双击**卡片或列表行看大图；`/` 或 `Ctrl+K` 聚焦搜索、`Ctrl+Z` 撤销、`空格` 已下载、`l` 喜欢
- **随机抽签**：池排除已下载与失效；行显示 `番号 📅 日期 标题` 与 `时间 ｜ 女优`；可标记/复制/切换版本/更新链接
- **条件抽签（老虎机）**：三格类别固定；点格子可固定某个值（不选=随机）；抽中后滚轮停 → 显示结果停 2.2 秒 → 跳回主界面用「时间+片商」筛选并选中该番号；顶部条件条可一键清除
- **标记**：整部（K/L/M）或单版本（链接选项的已下载/喜欢/状态），确认框浮在窗口上；1.8 秒自动写回 Excel
- **撤销**：Ctrl+Z 或按钮，最多 200 步
- **发行日期**：`javdb_dates.json` 缓存；缺失自动联网抓
- **更新检查（在线更新）**：读取 `update.json`（`version`/`notes`/`exe` 三项），在「🆙 更新」里比较 `APP_VERSION`；有新版本则下载 `exe` 覆盖并自动重启。**默认更新源**已内置：`https://cdn.jsdelivr.net/gh/zedsnnn/LTZ-Manager@main/update.json`（GitHub 仓库 `zedsnnn/LTZ-Manager`）；可在 `config.json` 写 `update_manifest` 覆盖（本地路径或 URL）
- **发新版（在线更新流程）**：改 `app/config.py` 的 `APP_VERSION` → 重新打包 exe → 在 GitHub 仓库 `LTZ-Manager` 的 Releases 上传新 exe（资产名 `LTZ-Manager.exe`，用 `latest/download` 地址即可）→ 改仓库根 `update.json` 的 `version`/`notes`（`exe` 保持 `https://github.com/zedsnnn/LTZ-Manager/releases/latest/download/LTZ-Manager.exe`）→ 提交。用户的「🆙 更新」即可发现并更新

---

## 7. 常见改动任务（给 AI 的操作指引）

> 原则：改完先在 `源码/` 下 `python main.py` 冒烟测试，再重新打包 exe（第 8 节）。

1. **改随机抽签顺序/层级**：`draw.py pick_hierarchical`；想加新层（如按分类）在此加。行文字在 `dates.py _draw_text`。
2. **改条件抽签三格或顺序**：`slot.py SLOT_CATS`、`_slot_plan`、`_slot_vals`、`_slot_series/_slot_era`；主界面筛选状态在 `_slot_show_in_main` / `_slot_filter`。
3. **改结果停留时间**：`slot.py finish()` 里的 `win.after(2200, ...)`。
4. **改拉杆外观/手感**：`slot.py handle_pos / draw_lever / on_drag / spring_back`；常量 `PIVOT/REST_Y/FULL_Y`。
5. **改音效**：换 `sounds/*.wav` 即可；触发点在 `slot.py`（`on_press/on_release/do_spin/reel_tick/finish`）；`sound.py` 负责播放/开关。
6. **加/改按钮**：主界面 `ui.py`、随机抽签 `draw.py`、老虎机 `slot.py`；业务方法放 `actions.py`。**功能同步**：主界面和抽签界面尽量都提供入口。
7. **改数据列**：改 `config.py COLS`；同步 `store.py` 读写、`dates.py/ui.py` 展示；别破坏 `链接选项` 的 5 列一组布局。
8. **改搜索/筛选/时间段**：`store.py` 的 `_match_token`（字段前缀/评分比较）、`_pass_query`（多词 AND）、`_date_bound`/`_pass_date`（时间段）、`reload_rows`；侧栏 UI 在 `ui.py`（`d_from`/`d_to`/`set_era`/`apply_date_filter`/`clear_date_filter`）；`draw.py`/`slot.py` 的池子已改用同一套 `_pass_query`/`_pass_date`；筛选按钮：全部/未下载/已下载/喜欢/失效。
9. **改封面行为**：`ui.py load_cover/_fetch_cover`（加载/补抓）、`_show_cover_viewer`（大图查看器：缩放窗口自适应，初始至少 720 宽）、`draw.py _draw_fetch_cover`、`slot.py fetch_cover`；缓存目录由 `config.resolve_cover_dir` 决定。
10. **改窗口尺寸/布局**：`app.py` 里 `geometry`/minsize；`slot.py slot_machine` 的窗口创建。
11. **改界面外观/主题**：`ui.py` 顶部 `THEMES`（dark/light 两套颜色）；控件颜色都取 `self._pal()`；主题切换走 `_toggle_theme()` → `_rebuild_ui()`（重建主界面，保留搜索/筛选/选中状态）。
12. **改封面墙卡片/每页数量**：`_make_card`（卡片内容）、`_poster_photo`（封面裁剪/模糊）、`_render_poster`（列数 `cols`、每页数量 `page_size=60`，在 `_load_ui_cfg` 里改）；`_render_pager`/`_goto_page` 分页。
13. **加左侧快捷筛选**：`_open_picker(kind)` 选值后写入搜索框 `前缀:值`；新过滤器想进抽签池也在 `_pass_query`/`_pass_date` 加（draw/slot 已统一调用）。

---

## 8. 重新打包 exe

在 `源码/` 目录（项目根）执行：

```
python -m PyInstaller --onefile --noconsole --name "LTZ片库管理" ^
  --add-data "sounds;sounds" --distpath dist --workpath build --specpath . main.py
```

- 必须带 `--add-data "sounds;sounds"`，否则 exe 没有音效
- 依赖：`pyinstaller`、`openpyxl`、`Pillow`（以及运行源码所需依赖）
- 产物：`dist/LTZ片库管理.exe`（约 30MB）
- 改版本号：改 `app/config.py` 的 `APP_VERSION`（同时会显示在界面/更新检查里）

---

## 9. 发版 / 整合包清单（本项目约定）

每次发整合包必须满足：

1. **包含封面**：`封面缓存/` 独立文件夹，作品 **100% 覆盖**（离线可用）+ `说明.txt`；**不依赖对方联网抓封面**
2. **AI说明书**：`AI说明书.md` 包根目录 + `源码/` 各一份（即本文件）
3. **升级概要**：`升级概要.md`（覆盖升级步骤 + 本次改动 + 数据概况 + 包内容）
4. 其它：`LTZ片库管理.exe`、`数据/`（xlsx + dates）、`源码/`（含 README/AI说明书/sounds）、`说明书.md`、`更新日志.md`、`更新发布示例/update.json`
5. **可覆盖升级**：解压全部替换旧目录即可；**不要打包 `config.json` / `slot_sound.json`**（保留对方自己的配置）；封面目录放 exe 同目录 `封面缓存/`，程序自动识别
   - **版本记录同步（用户规定）**：**每次更新/发版都必须同步更新 `说明书.md`（功能/用法变化）和 `更新日志.md`（版本、日期、问题、修复、数据变化）**，并更新 `升级概要.md`；写清楚以便以后查错和更正
6. 打包版数据：清空 `已下载/喜欢`（主表 K/L 全否、链接选项对应列清空）；建议移除无标题/重复的空壳行并记录
7. 版本号递增，zip 名带版本号（如 `LTZ片库管理_v1.5.3_含数据_支持更新.zip`）
8. 发版前自检：①exe 能启动 ②封面数与作品数一致且图片可打开 ③没有指向作者机器路径的文档 ④`升级概要/更新日志` 已更新

---

## 10. 注意事项 / 已知坑

- **openpyxl**：`ws.cell(r, c, value=None)` 不会把单元格清空（只有非 None 才赋值）；清空要 `ws.cell(r, c).value = None`（打包清标记时踩过）
- Excel 被 WPS/Excel 占用时保存会失败并重试；改数据前先关闭 WPS
- 主表可能有空行（历史遗留），`ws.max_row` ≠ 唯一番号数；统计用唯一番号
- Windows 中文 `.ps1` 要 UTF-8 BOM；Python 源码统一 UTF-8
- Tk 截图测试：需 `ctypes.windll.shcore.SetProcessDpiAwareness(2)`；不要盲点桌面
- MCI waveaudio 不支持 `setaudio` 调音量（err 261）；音量靠 wav 电平；`winsound` 是单路回退
- 抽签状态：`state["busy"]`（防重复拉杆）、`state["angle"]` 0–90、`state["drag_off"]`；主界面筛选 `_slot_filter`/`_slot_exclude_dl`，`clear_slot_filter()` 清除
- 抽签池不含「失效」；`reload_rows` 在 `_slot_filter` 生效时也排除失效/已下载
- F 列必须匹配选项标签；`链接选项` 最多 5 版；`状态=失效` 的版本抽签跳过
- 封面文件名 = 大写的番号（`SSIS-001.jpg`）；部分老作品 R 列/番号可能缺失，补封面需先补 R 链接
- `APP_VERSION` 影响显示与更新检查；发版前改
- `config.json` 必须写在 exe（或源码）同目录：`app_base()` / `conf_path()`；不要写进 `_MEIPASS`（打包后是临时目录，退出即丢）
- 音效文件路径：冻结后优先 `exe 同目录/sounds`，其次 `_MEIPASS/sounds`；源码运行读 `项目目录/sounds`
- 数据/封面/配置路径解析顺序见第 3 节；不要写死盘符

---

## 11. 数据来源与扩展（开源思路）

- 作品信息、链接、评分、片商、日期、封面来自 javdb 等公开页面的采集结果，**仅供学习研究**；数据准确性由数据源决定，展示/抽签逻辑不保证每条链接可用
- 维护脚本（列表审计、详情抓取、补录、分类翻译、链接同步、封面下载、音效生成、听译等）在作者侧另有实现，**不随本包附带**；本包不依赖它们运行
- 想自己写维护脚本时，只需遵守第 4 节的 Excel/目录格式：
  - 新增作品：在 `ltx-文库` 追加一行；在 `链接选项` 追加对应版本组（标签/链接/已下载/喜欢/状态）；R 列填 `https://javdb.com/v/<vid>`；封面存 `封面缓存/<番号>.jpg`
  - 日期写 `数据/javdb_dates.json`；喜欢/已下载/失效按约定写 `是/否`、`正常/失效`
- 建议把自动化脚本与数据放在同一仓库的 `tools/` 下（自行命名），不要把个人信息路径提交到公开仓库

---

## 12. 自测清单（改完/发版前）

- [ ] `cd 源码 && python main.py` 能起窗口，加载 Excel 正常
- [ ] 搜索中文/日文/番号；筛选 全部/未下载/已下载/喜欢/失效
- [ ] 标记已下载/喜欢/失效 → 保存 → 重开生效；撤销可用
- [ ] 随机抽签（🎲）无封面缺失、条件抽签（🎰）三格/拉杆/音效/2.2秒停留/跳主界面正常
- [ ] 封面能显示（本地 `封面缓存/`，断网也正常）；`封面缓存` 张数 = 作品数（或已记录例外）
- [ ] 打包：exe 启动正常；包内 `升级概要.md`、`AI说明书.md`、`说明书.md`、`更新日志.md`、`数据/`、`封面缓存/`、`源码/` 齐全；不含 `config.json`
- [ ] 文档中没有作者机器绝对路径；版本号与 zip 名一致

---

## 13. 版本变更摘要

- **v1.6.0**：内置在线更新默认源（GitHub 仓库 `zedsnnn/LTZ-Manager` 的 `update.json`，jsDelivr 镜像）；「🆙 更新」开箱可用；发版流程写入本说明书；其余同 v1.5.9
- **v1.5.9**：布局调整——右侧详情面板 330→252；封面卡片缩小（封面 126×78、字号/间距收紧），1240×800 默认窗口 **每屏 4 列×4 行=16 部**（每页仍 60，可滚动/翻页）；查看器/详情封面自适应；隐私模糊同步
- **v1.5.8**：界面重做（封面墙/列表双视图、每页 60 分页、深/浅主题、隐私模糊、排序、右键菜单、快捷筛选弹窗、双击看大图、`/` 与 `Ctrl+K` 搜索）；参考 JavSP-Web / MediaChips / Mochi / SoulSync / Raftel
- **v1.5.7**：搜索增强（多词空格 AND；字段前缀 女优/片商/分类/年/日期/状态/评分/番号/标题/备注；覆盖番号/标题/女优/分类/片商/日期/状态/评分/备注）；侧栏新增**时间段筛选**（起/止 + 快捷 ≤2020 / 21-24 / 25+ / 应用 / 清除）；随机抽签与条件抽签池子同步使用搜索+时间段条件
- **v1.5.6**：封面支持从压缩包自动读取——`封面缓存/` 文件夹缺失时，自动从同目录 zip（含 `封面缓存/*.jpg`）提取；文档说明「封面在压缩包 `封面缓存/` 里」
- **v1.5.5**：封面大图查看器重做（窗口可缩放/最大化，图片按窗口自适应，不再固定小窗口；点一下/Esc 关闭）；包内封面仍 200px 缩略图（清晰度受原图限制，可自行替换更大原图）
- **v1.5.4**：修复「每次打开都要重新选 Excel」：`config.json` 现在写到 exe 同目录（以前写进临时目录会丢）；启动自动识别 `数据/LTX3160+LTZ_合并.xlsx`；选择 Excel 时自动定位 `封面缓存/`；更新检查也读 exe 目录 config
- **v1.5.3**：文档清理（去作者机器路径、改为包内相对路径与开源使用说明）；打包必备 `升级概要.md` + `AI说明书.md`（包根+源码）；封面 5912 张 100% 覆盖；打包版 5912 部
- **v1.5.2**：封面补齐 5912 张；封面单独放 `封面缓存/`（含说明.txt）；打包版移除 14 条空壳/重复行 → 5912 部
- **v1.5.1**：随机抽签窗口/主界面/老虎机缺封面自动联网补抓（代理失败直连）；打包附带封面缩略图
- **v1.5.0**：条件抽签（老虎机）重做（时间/片商/番号 + 2.2s 结果停留 + 拟真拉杆 + 音效）；随机抽签改时间→女优→番号；中文/日文搜索修复；链接类型前缀；补录 tag390 1068 部 → 全库 5926 部
- **v1.4.0**：发行日期展示与抓取；抽签/保存性能优化
- **v1.3**：界面重做（右侧详情面板、封面/评分/链接版本）；搜索忽略分隔符

## 14. 免责声明

- 本项目是本地 Excel 管理与抽签小工具，不提供、不托管任何内容；数据来自公开网页采集，仅供学习研究
- 请遵守所在地法律法规，仅用于个人合法用途；因使用/分发产生的任何后果由使用者自行承担
- 封面图片版权归原站点/版权方所有，仅作索引缓存；如介意请自行删除 `封面缓存/`
