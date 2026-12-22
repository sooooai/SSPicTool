# SSPicTool

SSPicTool 是一个 Windows 托盘小程序，配合 **WPS 表格** 或 **Excel** 使用，按**货号**查找商品图片。当前版本：**5.0**。

SSPicTool is a Windows tray utility for **WPS Spreadsheets** / **Excel**. It looks up product images by **product code**. Current version: **5.0**.

![SSPicTool 5.0 功能演示 / Feature demo](demo/SSPicTool_功能演示.gif)

## 功能 / Features

- **鼠标悬浮预览 / Hover preview**：在表格里把鼠标移到某个货号上，对应商品图片显示在鼠标右侧。预览只读图片文件夹，**不会修改表格**。
- **插入图片到表格 / Insert images into sheet**：在货号列后面新增一列图片列，按货号嵌入图片，并**另存为新文件**。原表格不被修改。
- **中英界面 / Chinese & English UI**：托盘菜单可切换语言，默认中文；选择会记住。语言菜单本身为中英双语：`语言 / Language`、`中文 / Chinese`、`English / 英文`。

程序不需要另外安装支持包，双击即可运行。No extra runtime install is required beyond .NET Framework 4.8 (usually already on Windows).

---

## 下载 / Download

发布附件：`SSPicTool_v5.0.exe`

Release asset: `SSPicTool_v5.0.exe`

---

## 使用前准备 / Before you start

1. 把 `SSPicTool_v5.0.exe` 放在一个文件夹里。  
   Place `SSPicTool_v5.0.exe` in a folder.
2. 把商品图片放在程序旁边的 `pic` 文件夹，或在托盘菜单里选择你自己的图片文件夹。  
   Put product images in a nearby `pic` folder, or choose a folder from the tray menu.
3. **图片文件名必须是商品货号**，例如 `1176573-ALK.jpg`。  
   **Image file names must be the product codes.**
4. 只搜索该文件夹第一层（不含子文件夹）。  
   Only the top level of that folder is scanned.
5. 表格请使用 **.xlsx**。若是 `.xls` / `.et`，请先另存为 `.xlsx`。  
   Use **.xlsx** workbooks.

![图片文件夹：文件名就是货号 / Image folder named by product code](screenshots/01_图片文件夹_按货号命名.png)

| 功能 Feature | 支持格式 Supported formats |
| --- | --- |
| 悬浮预览 Hover preview | `.jpg` `.jpeg` `.png` `.bmp` `.gif` `.webp` |
| 插入图片 Insert images | `.jpg` `.jpeg` `.png` `.bmp` `.gif` `.tif` `.tiff` |

---

## 启动和退出 / Start & exit

1. 双击 `SSPicTool_v5.0.exe`。启动后**不弹主窗口**，只在托盘显示图标（可能收在“显示隐藏的图标”小箭头里）。  
   Double-click `SSPicTool_v5.0.exe`. It stays in the tray only (may be inside the overflow chevron).

![启动后只在托盘显示图标 / Tray icon after start](screenshots/02_启动后_托盘图标.png)

2. 若程序已在运行，再次启动会弹出双语提示：  
   If already running, a bilingual dialog appears:

   - 标题 / Title: `SSPicTool 5.0 — 程序已经运行 / Already running`
   - 正文 / Body: `程序已经运行` + `The program is already running`
   - 按钮 / Button: `确定 / OK`

![再次启动：程序已经运行 / Already running dialog](screenshots/05_再次启动_程序已经运行.png)

3. 托盘右键菜单（中文示例；切到英文后菜单为英文，语言项仍为双语）：

![托盘右键菜单 / Tray right-click menu](screenshots/03_托盘右键菜单.png)

| 中文 | English |
| --- | --- |
| 插入图片到表格… | Insert images into sheet… |
| 暂停预览 / 继续预览 | Pause preview / Resume preview |
| 选择图片文件夹… | Choose image folder… |
| 图片最大显示宽度… | Max image display width… |
| 当前图库：… | Gallery: … |
| 语言 / Language → 中文 / Chinese · English / 英文 | (same bilingual labels) |
| 退出 | Exit |

关闭“插入图片”窗口不会退出程序。右键托盘选“退出”才会退出。  
Closing the insert window does not quit; use **Exit** on the tray menu.

---

## 语言切换 / Language

- 默认中文。Default: Chinese.
- 托盘右键 → `语言 / Language` → 选择 `中文 / Chinese` 或 `English / 英文`。当前语言会打勾。  
  Tray → **语言 / Language** → choose; the current one is checked.
- 选择会写入设置文件，与图库路径、最大宽度一起保存；下次启动仍使用。  
  Saved with gallery path and max width.
- “程序已经运行”对话框**始终中英双语**，与当前语言无关。  
  The already-running dialog is **always bilingual**.

![语言子菜单 / Language submenu](screenshots/04_语言子菜单.png)

设置文件位置（沿用旧版目录，以便继承已保存的图库与宽度）：  
Settings file (same folder as older builds so gallery/width are kept):

`%APPDATA%\图片查找工具\settings.txt`

其中可含：

```
PicDir=...
MaxWidth=200
Language=zh
```

`Language=en` 表示英文。`Language=zh` 或未写则中文。

---

## 鼠标悬浮预览 / Hover preview

1. 确认托盘菜单里“当前图库 / Gallery”正确。
2. 用 WPS 或 Excel 打开含货号的表格并置于前台。
3. 鼠标移到货号单元格上，若有同名图片，会显示在鼠标右侧。
4. 默认最大显示宽度 **200** 像素；可在托盘菜单中修改（20～10000），高度按比例缩放，小图不放大。

![悬浮预览：鼠标停在货号上 / Hover preview](screenshots/06_悬浮预览_货号.png)

![移到另一个货号，预览随之更换 / Preview follows another code](screenshots/07_悬浮预览_换一个货号.png)

![图片最大显示宽度 / Max image display width](screenshots/13_最大宽度_中文.png)

---

## 插入图片到表格 / Insert images

1. 先关闭 WPS/Excel 中已打开的同一份表格。
2. 托盘右键 → 插入图片到表格… / Insert images into sheet…
3. 选择 `.xlsx`，确认工作表、货号列、标题行后执行。
4. 结果会**另存新文件**；未找到图片的货号计数以红色显示。再次打开窗口时结果区会清空。

中文界面示例 / Chinese UI:

![插入窗口（中文）/ Insert window (Chinese)](screenshots/08_插入窗口_中文.png)

English UI (after switching language):

![Insert window (English)](screenshots/09_插入窗口_英文.png)

选择表格后 / After choosing a workbook:

![已选择表格并自动预选 / Workbook selected](screenshots/10_插入窗口_已选表格.png)

插入完成 / When finished:

![插入完成 / Insert completed](screenshots/11_插入完成.png)

生成的表格会在货号列后增加「图片」列：

![生成的表格：图片列 / Generated sheet with Image column](screenshots/12_生成的表格_图片列.png)

---

## 从源码编译 / Build from source

需要 .NET SDK（可编译 `net48`）：

```bash
cd src/proj
dotnet build -c Release -o ../../out
```

输出：`SSPicTool_v5.0.exe`

---

## 版本说明 / Version notes

- **5.0**：产品名改为 SSPicTool；新增中英界面与语言菜单；“程序已经运行”始终双语。
- 功能行为与 4.8 一致（托盘运行、悬浮预览、插入另存、单实例、默认宽度 200 等）。

---

## 许可证 / License

MIT License. Copyright (c) 2026 帅 宋. See [LICENSE](LICENSE).
