# LTZ 片库管理

Windows 桌面工具：读写 Excel 片库（`ltx-文库` + `链接选项`），支持搜索、筛选、标记已下载/喜欢/失效、
链接版本管理、随机抽签、条件抽签（老虎机）、封面、撤销、发行日期（javdb 缓存）、在线更新检查。

**随机抽签（🎲）**：按「时间（怀旧/经典/现代/未知）→ 女优 → 番号」逐层随机（每层按作品数加权，保证每部作品等概率）；每行显示 时间｜女优，日期缺失/无女优分别归入「未知时间」「未知女优」。抽签池跟随主界面搜索框与筛选。

**搜索**：支持中日文（田中ねね、三上悠亞）与英文/数字；忽略空格、横杠、下划线。

条件抽签三格 = 时间 / 片商 / 番号（固定不可切；点格子可从列表里选一个固定值，不选=随机）；按 时间→厂牌→番号 分层抽；抽签池跟随主界面搜索框；出结果后主界面按 时间+厂商 筛选并选中该番号；「时间」：怀旧 = 2020 及以前，经典 = 2021-2024，现代 = 2025-2026 及以后；
抽中后老虎机窗口关闭，主界面自动按三条件筛选并选中抽中的作品（顶部可点「清除条件」）。

## 项目结构

```
ltz_app/
├─ main.py              入口：创建 Tk 窗口并启动 App
├─ app/                 应用包
│  ├─ config.py         版本号、路径、列映射、config.json / Excel 路径解析
│  ├─ store.py          Excel 读写与保存：reload、reload_rows、后台 _saver、_watch_excel、record、choose_file
│  ├─ dates.py          发行日期：javdb_dates.json 缓存读取、按需抓取 javdb 详情页、刷新显示
│  ├─ actions.py        操作：确认框、标记已下载/喜欢/失效、评分、撤销、复制链接/番号、更新链接
│  ├─ ui.py             主界面：布局构建、筛选/搜索、右侧详情、封面、更新检查、更新日志
│  ├─ draw.py           随机抽签窗口：先抽时间→再抽女优→再抽番号；每行独立操作 + 链接版本按钮 + 发行日期/时间/女优显示
│  ├─ slot.py           条件抽签（老虎机）：三格固定 时间/片商/番号（点格子可手动选值或随机）+ 手杆；结果跳回主界面按 时间+片商 筛选并选中番号
│  ├─ sound.py          老虎机音效（MCI 多路播放，支持叠放；slot_sound.json 开关）
│  └─ app.py            App = StoreMixin + DatesMixin + ActionsMixin + UiMainMixin + DrawMixin + SlotMixin
├─ legacy/              旧版单文件 source 备份（ltz_app_v1.4.0_singlefile.py）
├─ dist/                打包后的 exe（LTZ片库管理.exe）
├─ build/               PyInstaller 中间文件
├─ release_v1.5/        发版整合包内容
├─ ltz_app.py           （已废弃）旧单文件版，改为从 main.py 启动
├─ README.md            本文件
└─ AI说明书.md          给 AI / 开发者的开发、数据流水线与打包指南
```

## 运行（源码）

```
python main.py
```

需要 Python 3.10+、tkinter、openpyxl、Pillow（仅封面用）。

## 打包

```
pyinstaller --onefile --noconsole --name "LTZ片库管理" --distpath dist --workpath build --specpath . main.py
```

## 在线更新

- 默认更新源：`https://cdn.jsdelivr.net/gh/zedsnnn/LTZ-Manager@main/update.json`（GitHub 仓库 `zedsnnn/LTZ-Manager`）
- 点「🆙 更新」检查；有新版本会下载 `exe` 并自动替换重启；`config.json` 的 `update_manifest` 可覆盖
- 发新版：改 `APP_VERSION` → 重新打包 exe → 上传 GitHub Release（资产 `LTZ-Manager.exe`）→ 改仓库 `update.json` 的 `version`/`notes`

## 数据与配置

- Excel：`config.json` 的 `xlsx`（写在 exe 同目录）；未配置时自动用 exe 同目录 `数据\LTX3160+LTZ_合并.xlsx`，都没有才提示选择（选一次就记住）
- 封面：`config.json` 的 `cover_dir`；默认按 Excel 同目录 `封面缓存/` → exe 同目录 `封面缓存/` 查找
- 发行日期缓存：Excel 同目录 `javdb_dates.json`
- 代理：`config.json` 可选 `proxy`（抓发行日期用），默认 `http://127.0.0.1:7897`

## 片商（Maker）

- Excel ltx-文库 T 列 = 片商（数据里已填好；作者侧抓取脚本未随包附带，不影响使用）
- 条件抽签的「片商」格可抽 マドンナ(Madonna)、S1 NO.1 STYLE 等厂牌

## 链接选项标签约定

- 磁力链接：`磁力｜LTX磁力` / `磁力｜LTX磁力2` …
- ed2k 链接：`ed2k｜LTX·修复 9.9G` …
- 主表 F 列的当前值 = 对应选项标签；下拉来自 `链接选项` 表

## 改功能建议

- 改数据结构/列：只改 `app/config.py` 的 `COLS`
- 加操作按钮：`app/actions.py` 加方法，`app/ui.py`（主界面）和 `app/draw.py`（抽签）同步加按钮
- 改抽签逻辑：`app/draw.py`
- 改条件抽签（老虎机/手杆/三格条件）：`app/slot.py`
- 改保存/重载逻辑：`app/store.py`

**条件抽签音效**：`app/sound.py`（MCI 多路播放，可叠加）+ `sounds/*.wav`（grab/lever/spin/stop/win，已随包附带；作者侧音效生成脚本未随包）；窗口右上角「🔊 音效 / 🔇 静音」开关，记忆在 `slot_sound.json`。

**抽签结果停留**：滚轮全部停下后先显示「🎉 抽中 番号 + 条件」并停留 2.2 秒（期间禁止再拉杆、播放中奖音），随后跳回主界面筛选并选中；「换一个结果」仍立即跳转。
