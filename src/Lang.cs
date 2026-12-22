using System;

namespace PicHover
{
    public enum AppLanguage
    {
        Chinese,
        English
    }

    // 界面文案：中文 / 英文，手动切换，默认中文
    public static class Lang
    {
        public static AppLanguage Current = AppLanguage.Chinese;
        public static event Action Changed;

        public static bool IsEnglish { get { return Current == AppLanguage.English; } }

        public static void Set(AppLanguage lang)
        {
            if (Current == lang) return;
            Current = lang;
            try { Settings.SaveLanguage(lang); } catch { }
            var h = Changed;
            if (h != null) h();
        }

        public static string T(string zh, string en)
        {
            return IsEnglish ? en : zh;
        }

        public static string ProductName { get { return "SSPicTool"; } }
        public static string ProductWithVersion { get { return "SSPicTool 5.0"; } }

        public static string TrayTip
        {
            get { return IsEnglish ? "SSPicTool 5.0" : "SSPicTool 5.0"; }
        }

        public static string TrayTipPaused
        {
            get { return T("SSPicTool 5.0（已暂停）", "SSPicTool 5.0 (Paused)"); }
        }

        public static string MenuInsert { get { return T("插入图片到表格…", "Insert images into sheet…"); } }
        public static string MenuPause { get { return T("暂停预览", "Pause preview"); } }
        public static string MenuResume { get { return T("继续预览", "Resume preview"); } }
        public static string MenuFolder { get { return T("选择图片文件夹…", "Choose image folder…"); } }
        public static string MenuMaxWidth { get { return T("图片最大显示宽度…", "Max image display width…"); } }
        public static string MenuMaxWidthCurrent(int w)
        {
            return T("图片最大显示宽度…（当前 " + w + " 像素）", "Max image display width… (now " + w + " px)");
        }
        public static string MenuGallery(string path)
        {
            return T("当前图库：", "Gallery: ") + path;
        }
        public static string MenuExit { get { return T("退出", "Exit"); } }
        public static string MenuLanguage { get { return "语言 / Language"; } }
        public static string MenuLangZh { get { return "中文 / Chinese"; } }
        public static string MenuLangEn { get { return "English / 英文"; } }

        public static string PathUnset { get { return T("（未设置）", "(not set)"); } }

        public static string BalloonStartedTitle { get { return T("已启动", "Started"); } }
        public static string BalloonStartedText
        {
            get
            {
                return T(
                    "把鼠标移到 WPS / Excel 表格中的货号上，右侧会显示对应图片。右键托盘图标可打开“插入图片到表格”窗口。",
                    "Hover the mouse over a product code in WPS / Excel to preview the image on the right. Right-click the tray icon to open Insert images into sheet.");
            }
        }
        public static string BalloonGalleryTitle { get { return T("图库已更新", "Gallery updated"); } }
        public static string BalloonMaxWidthTitle { get { return T("已设置", "Saved"); } }
        public static string BalloonMaxWidthText(int w)
        {
            return T(
                "图片最大显示宽度：" + w + " 像素（高度按比例缩放）",
                "Max image display width: " + w + " px (height scales proportionally)");
        }

        public static string FolderDialogDesc { get { return T("选择存放商品图片的文件夹", "Choose the folder that stores product images"); } }
        public static string OpenWindowFailed(string msg) { return T("无法打开窗口：", "Cannot open window: ") + msg; }

        public static string InsertTitle { get { return T("插入图片到表格 - SSPicTool 5.0", "Insert images into sheet - SSPicTool 5.0"); } }
        public static string LabelFile { get { return T("表格文件", "Workbook"); } }
        public static string LabelSheet { get { return T("工作表", "Worksheet"); } }
        public static string LabelCodeCol { get { return T("货号所在列", "Product code column"); } }
        public static string LabelHeaderRow { get { return T("标题所在行", "Header row"); } }
        public static string BtnChooseFile { get { return T("选择表格…", "Choose workbook…"); } }
        public static string BtnRun { get { return T("在货号列后面插入图片", "Insert images after code column"); } }
        public static string BtnOpenFolder { get { return T("打开新文件所在文件夹", "Open folder of new file"); } }

        public static string OpenFileTitle { get { return T("选择要插入图片的表格", "Choose a workbook to insert images into"); } }
        public static string OpenFileFilter { get { return T("Excel 表格 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*", "Excel workbooks (*.xlsx)|*.xlsx|All files (*.*)|*.*"); } }
        public static string MsgNeedXlsx
        {
            get
            {
                return T(
                    "目前支持 .xlsx 格式的表格。\r\n如果是 .xls 或 .et 文件，请先在 WPS 中“另存为” → “Excel 文件 (*.xlsx)”，再用本工具处理。",
                    "Only .xlsx workbooks are supported.\r\nIf you have a .xls or .et file, save it as “Excel Workbook (*.xlsx)” in WPS first, then use this tool.");
            }
        }
        public static string MsgTip { get { return T("提示", "Notice"); } }
        public static string MsgError { get { return T("错误", "Error"); } }
        public static string MsgOpenFailed(string msg) { return T("无法打开表格：", "Cannot open workbook: ") + msg; }
        public static string HintAuto { get { return T("（已自动预选，不对时可以修改）", "(auto-selected; change if wrong)"); } }
        public static string HintManual { get { return T("（未能自动识别，请手动选择货号列）", "(could not auto-detect; choose the code column)"); } }
        public static string StatusReadSheetFailed(string msg) { return T("读取工作表失败：", "Failed to read worksheet: ") + msg; }

        public static string ColLabel(string letter, string header, string samplesJoined, bool empty)
        {
            if (IsEnglish)
            {
                string s = letter + " col";
                if (header.Length > 0) s += " | header: " + (header.Length > 18 ? header.Substring(0, 18) + "…" : header);
                if (samplesJoined.Length > 0) s += " | sample: " + samplesJoined;
                if (empty) s += " (empty)";
                return s;
            }
            string zh = letter + " 列";
            if (header.Length > 0) zh += "｜标题：" + (header.Length > 18 ? header.Substring(0, 18) + "…" : header);
            if (samplesJoined.Length > 0) zh += "｜内容示例：" + samplesJoined;
            if (empty) zh += "（空列）";
            return zh;
        }

        public static string ErrNeedWorkbook { get { return T("请先选择表格文件。", "Please choose a workbook first."); } }
        public static string ErrNeedCodeCol { get { return T("请选择货号所在列。", "Please choose the product code column."); } }
        public static string ErrNoGallery(string gallery)
        {
            string path = gallery.Length > 0 ? (IsEnglish ? ": " : "：") + gallery : "";
            return T(
                "找不到图片文件夹" + path + "。\r\n请在屏幕右下角的托盘图标上点鼠标右键，用“选择图片文件夹…”选择存放商品图片的文件夹。",
                "Image folder not found" + path + ".\r\nRight-click the tray icon in the lower-right corner and use “Choose image folder…” to select the product image folder.");
        }
        public static string StatusWorking { get { return T("正在处理，请稍候…", "Working, please wait…"); } }
        public static string StatusDonePrefix(int total, int matched)
        {
            return T(
                "完成：共 " + total + " 个货号，找到图片 " + matched + " 个，未找到 ",
                "Done: " + total + " codes, found " + matched + ", missing ");
        }
        public static string StatusDoneSuffix(string fileName)
        {
            return T(" 个。\n已生成 " + fileName, ".\nCreated " + fileName);
        }
        public static string StatusFailed(string msg) { return T("失败：", "Failed: ") + msg; }
        public static string StatusIncomplete(string msg) { return T("未完成：", "Not finished: ") + msg; }
        public static string MsgIoFailed(string msg)
        {
            return T(
                "文件读写失败：" + msg + "\r\n如果表格正在 WPS / Excel 中打开，请先关闭它再试。",
                "File read/write failed: " + msg + "\r\nIf the workbook is open in WPS / Excel, close it and try again.");
        }

        public static string MaxWidthTitle { get { return T("图片最大显示宽度 - SSPicTool 5.0", "Max image display width - SSPicTool 5.0"); } }
        public static string MaxWidthLabel { get { return T("图片最大显示宽度（像素）：", "Max image display width (pixels):"); } }
        public static string MaxWidthHint
        {
            get
            {
                return T(
                    "只限制横向宽度，高度按比例缩放。\n比该宽度小的图片保持原大小，不放大。\n可输入 " + Settings.MinMaxWidth + " ～ " + Settings.MaxMaxWidth + "，默认 " + Settings.DefaultMaxWidth + "。",
                    "Only limits width; height scales proportionally.\nSmaller images keep their original size.\nEnter " + Settings.MinMaxWidth + " – " + Settings.MaxMaxWidth + ", default " + Settings.DefaultMaxWidth + ".");
            }
        }
        public static string BtnOk { get { return T("确定", "OK"); } }
        public static string BtnCancel { get { return T("取消", "Cancel"); } }
        public static string MaxWidthInvalid
        {
            get
            {
                return T(
                    "请输入 " + Settings.MinMaxWidth + " 到 " + Settings.MaxMaxWidth + " 之间的整数。",
                    "Enter an integer between " + Settings.MinMaxWidth + " and " + Settings.MaxMaxWidth + ".");
            }
        }
        public static string MaxWidthMsgTitle { get { return T("图片最大显示宽度", "Max image display width"); } }

        // 程序已运行：始终中英双语，与当前语言无关
        public static string AlreadyRunningTitle { get { return "SSPicTool 5.0 — 程序已经运行 / Already running"; } }
        public static string AlreadyRunningBody { get { return "程序已经运行\r\nThe program is already running"; } }

        public static string ImageColumnName { get { return "图片"; } }
        public static string ErrInvalidXlsx { get { return T("这不是有效的 .xlsx 文件。", "This is not a valid .xlsx file."); } }
        public static string ErrPicDirMissing(string dir) { return T("图片文件夹不存在：", "Image folder does not exist: ") + dir; }
        public static string SummaryDone(int total, int matched)
        {
            return T(
                "完成！共 " + total + " 个货号，找到图片 " + matched + " 个，未找到 " + (total - matched) + " 个。",
                "Done! " + total + " codes, found " + matched + ", missing " + (total - matched) + ".");
        }
        public static string SummaryOutput(string path) { return T("已生成新文件：", "Created new file: ") + path; }
        public static string SummaryMissingHeader { get { return T("未找到图片的货号：", "Codes with no matching image:"); } }
        public static string MissingRow(string code, int row)
        {
            return T(code + "（第" + row + "行）", code + " (row " + row + ")");
        }
        public static string NoteImageReadFail(string name, string msg)
        {
            return T("图片无法读取：", "Cannot read image: ") + name + T("（", " (") + msg + T("）", ")");
        }
        public static string SheetHiddenSuffix { get { return T("（隐藏）", " (hidden)"); } }
        public static string SummaryMissingTruncated { get { return T("  ……（仅显示前 300 个）", "  … (showing first 300 only)"); } }
        public static string OutputNameSuffix { get { return "_图片"; } }

        public static string NoteCompressed
        {
            get
            {
                return T(
                    "图片已压缩为缩略图嵌入表格，发送给别人时不需要附带图片文件夹。",
                    "Images were embedded as thumbnails; you do not need to send the image folder.");
            }
        }
    }
}
