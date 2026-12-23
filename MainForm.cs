using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelSlimmer
{
    public class MainForm : Form
    {
        private class QueuedFileItem
        {
            public string FullPath { get; set; }
            public string DisplayText { get; set; }

            public override string ToString()
            {
                return DisplayText;
            }
        }

        private const string GitHubRepoUrl = "https://github.com/coffeedo-hi/ExcelSlimmer";
        private const string GitHubReleasesUrl = "https://github.com/coffeedo-hi/ExcelSlimmer/releases";

        private readonly AppLogger _logger;
        private readonly ExcelCompressor _compressor;

        private GroupBox _grpFile;
        private Panel _dropPanel;
        private Label _lblDropHint;
        private ListBox _lstFiles;
        private Button _btnBrowse;
        private Button _btnRemoveSelected;
        private Button _btnClearFiles;

        private readonly HashSet<string> _queuedFileSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private CheckBox _chkCleanEmpty;
        private CheckBox _chkCompressImages;
        private CheckBox _chkDeleteCroppedImages;
        private CheckBox _chkConvertPngToJpeg;
        private CheckBox _chkDeduplicateImages;
        private CheckBox _chkRemovePrinterSettings;
        private ComboBox _cboTargetPpi;
        private NumericUpDown _numJpegQuality;
        private NumericUpDown _numMaxImageDim;
        private CheckBox _chkRemoveCalcChain;
        private CheckBox _chkMinifyXml;

        private CheckBox _chkCustomOutputDir;
        private TextBox _txtOutputDir;
        private Button _btnBrowseOutputDir;

        private Button _btnExecute;
        private Button _btnOpenOutputFolder;
        private Button _btnOpenLog;
        private Button _btnClearStatus;

        private ProgressBar _progressBar;
        private Label _lblProgressText;

        private Panel _summaryBanner;
        private Label _lblSummaryTitle;
        private Label _lblSummaryDetail;

        private RichTextBox _rtbStatus;

        private string _lastOutputPath;
        private bool _isRunning;

        public MainForm()
        {
            string appDir = AppDomain.CurrentDomain.BaseDirectory;
            _logger = new AppLogger(appDir);
            _compressor = new ExcelCompressor(_logger);

            InitializeUI();

            _logger.LogInfo("應用程式已啟動 (EXCEL減肥壓縮工具 ver1.1)。");
            AppendStatus("歡迎使用 EXCEL減肥壓縮工具 ver1.1！", Color.FromArgb(30, 80, 140), true);
            AppendStatus("• 可一次拖曳多個 .xlsx / .xlsm 檔案（或資料夾）進視窗，或點擊「瀏覽新增...」複選檔案。", Color.FromArgb(70, 70, 70), false);
            AppendStatus("• 執行後會各自另存新檔（檔名加上 _compressed），絕不覆蓋或破壞原始檔案。", Color.FromArgb(70, 70, 70), false);
            AppendStatus("• LOG 紀錄位置：" + _logger.CurrentLogFilePath
                + (_logger.UsingFallbackDirectory ? "（程式目錄無寫入權限，已自動改存本機資料夾）" : ""), Color.Gray, false);
            AppendStatus("----------------------------------------------------------------", Color.Silver, false);
        }

        private void InitializeUI()
        {
            Text = "EXCEL減肥壓縮工具 ver1.1";
            Size = new Size(780, 860);
            MinimumSize = new Size(720, 800);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(245, 247, 250);
            Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            AllowDrop = true;

            try
            {
                Icon appIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (appIcon != null)
                {
                    Icon = appIcon;
                }
            }
            catch
            {
            }

            DragEnter += OnFormDragEnter;
            DragDrop += OnFormDragDrop;
            DragLeave += OnFormDragLeave;

            // Header Panel
            Panel headerPanel = new Panel();
            headerPanel.Dock = DockStyle.Top;
            headerPanel.Height = 64;
            headerPanel.BackColor = Color.FromArgb(24, 90, 58);
            headerPanel.Padding = new Padding(18, 10, 18, 8);

            Label lblTitle = new Label();
            lblTitle.Text = "EXCEL減肥壓縮工具 ver1.1";
            lblTitle.ForeColor = Color.White;
            lblTitle.Font = new Font("Microsoft JhengHei UI", 14.5F, FontStyle.Bold);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(18, 10);

            Label lblSubtitle = new Label();
            lblSubtitle.Text = "安全清理空白儲存格、壓縮內嵌圖片並最佳化打包（支援 .xlsx / .xlsm，不破壞原檔）";
            lblSubtitle.ForeColor = Color.FromArgb(215, 240, 225);
            lblSubtitle.Font = new Font("Microsoft JhengHei UI", 8.5F, FontStyle.Regular);
            lblSubtitle.AutoSize = true;
            lblSubtitle.Location = new Point(20, 39);

            headerPanel.Controls.Add(lblTitle);
            headerPanel.Controls.Add(lblSubtitle);

            // Main Content Container
            Panel mainPanel = new Panel();
            mainPanel.Dock = DockStyle.Fill;
            mainPanel.Padding = new Padding(18, 14, 18, 14);

            // 1. Drop Zone + File Queue Group
            _grpFile = new GroupBox();
            _grpFile.Text = " 1. 選擇或拖曳 Excel 檔案（支援同時多檔拖曳，目前 0 個檔案） ";
            _grpFile.Dock = DockStyle.Top;
            _grpFile.Height = 210;
            _grpFile.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Bold);
            _grpFile.ForeColor = Color.FromArgb(40, 40, 40);
            _grpFile.Padding = new Padding(12, 8, 12, 8);

            _dropPanel = new Panel();
            _dropPanel.Dock = DockStyle.Top;
            _dropPanel.Height = 44;
            _dropPanel.BackColor = Color.FromArgb(236, 246, 240);
            _dropPanel.BorderStyle = BorderStyle.FixedSingle;
            _dropPanel.AllowDrop = true;
            _dropPanel.DragEnter += OnFormDragEnter;
            _dropPanel.DragDrop += OnFormDragDrop;
            _dropPanel.DragLeave += OnFormDragLeave;

            _lblDropHint = new Label();
            _lblDropHint.Text = "將一或多個 Excel 檔案 (.xlsx / .xlsm) 拖曳到此處，或點擊右側「瀏覽新增...」複選";
            _lblDropHint.Dock = DockStyle.Fill;
            _lblDropHint.TextAlign = ContentAlignment.MiddleCenter;
            _lblDropHint.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _lblDropHint.ForeColor = Color.FromArgb(24, 90, 58);
            _lblDropHint.Cursor = Cursors.Hand;
            _lblDropHint.Click += OnBrowseClick;
            _dropPanel.Controls.Add(_lblDropHint);

            Panel fileQueuePanel = new Panel();
            fileQueuePanel.Dock = DockStyle.Fill;
            fileQueuePanel.Padding = new Padding(0, 8, 0, 0);

            Panel fileBtnPanel = new Panel();
            fileBtnPanel.Dock = DockStyle.Right;
            fileBtnPanel.Width = 104;
            fileBtnPanel.Padding = new Padding(8, 0, 0, 0);

            _btnBrowse = new Button();
            _btnBrowse.Text = "瀏覽新增...";
            _btnBrowse.Dock = DockStyle.Top;
            _btnBrowse.Height = 28;
            _btnBrowse.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _btnBrowse.FlatStyle = FlatStyle.System;
            _btnBrowse.Click += OnBrowseClick;

            Panel btnSp1 = new Panel { Dock = DockStyle.Top, Height = 5 };

            _btnRemoveSelected = new Button();
            _btnRemoveSelected.Text = "移除選取";
            _btnRemoveSelected.Dock = DockStyle.Top;
            _btnRemoveSelected.Height = 28;
            _btnRemoveSelected.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _btnRemoveSelected.FlatStyle = FlatStyle.System;
            _btnRemoveSelected.Enabled = false;
            _btnRemoveSelected.Click += OnRemoveSelectedClick;

            Panel btnSp2 = new Panel { Dock = DockStyle.Top, Height = 5 };

            _btnClearFiles = new Button();
            _btnClearFiles.Text = "清空清單";
            _btnClearFiles.Dock = DockStyle.Top;
            _btnClearFiles.Height = 28;
            _btnClearFiles.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _btnClearFiles.FlatStyle = FlatStyle.System;
            _btnClearFiles.Enabled = false;
            _btnClearFiles.Click += OnClearFilesClick;

            fileBtnPanel.Controls.Add(_btnClearFiles);
            fileBtnPanel.Controls.Add(btnSp2);
            fileBtnPanel.Controls.Add(_btnRemoveSelected);
            fileBtnPanel.Controls.Add(btnSp1);
            fileBtnPanel.Controls.Add(_btnBrowse);

            _lstFiles = new ListBox();
            _lstFiles.Dock = DockStyle.Fill;
            _lstFiles.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _lstFiles.SelectionMode = SelectionMode.MultiExtended;
            _lstFiles.HorizontalScrollbar = true;
            _lstFiles.IntegralHeight = false;
            _lstFiles.AllowDrop = true;
            _lstFiles.DragEnter += OnFormDragEnter;
            _lstFiles.DragDrop += OnFormDragDrop;
            _lstFiles.KeyDown += OnFileListKeyDown;

            fileQueuePanel.Controls.Add(_lstFiles);
            fileQueuePanel.Controls.Add(fileBtnPanel);

            Panel outputDirPanel = new Panel();
            outputDirPanel.Dock = DockStyle.Bottom;
            outputDirPanel.Height = 32;
            outputDirPanel.Padding = new Padding(0, 6, 0, 0);

            _chkCustomOutputDir = new CheckBox();
            _chkCustomOutputDir.Text = "指定輸出資料夾：";
            _chkCustomOutputDir.AutoSize = true;
            _chkCustomOutputDir.Dock = DockStyle.Left;
            _chkCustomOutputDir.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkCustomOutputDir.Padding = new Padding(0, 2, 4, 0);
            _chkCustomOutputDir.CheckedChanged += OnCustomOutputDirChanged;

            _btnBrowseOutputDir = new Button();
            _btnBrowseOutputDir.Text = "選擇...";
            _btnBrowseOutputDir.Dock = DockStyle.Right;
            _btnBrowseOutputDir.Width = 76;
            _btnBrowseOutputDir.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _btnBrowseOutputDir.FlatStyle = FlatStyle.System;
            _btnBrowseOutputDir.Enabled = false;
            _btnBrowseOutputDir.Click += OnBrowseOutputDirClick;

            Panel outSpacer = new Panel { Dock = DockStyle.Right, Width = 6 };

            _txtOutputDir = new TextBox();
            _txtOutputDir.Dock = DockStyle.Fill;
            _txtOutputDir.ReadOnly = true;
            _txtOutputDir.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _txtOutputDir.Text = "（預設：與各原始檔案相同資料夾）";
            _txtOutputDir.Enabled = false;

            outputDirPanel.Controls.Add(_txtOutputDir);
            outputDirPanel.Controls.Add(outSpacer);
            outputDirPanel.Controls.Add(_btnBrowseOutputDir);
            outputDirPanel.Controls.Add(_chkCustomOutputDir);

            _grpFile.Controls.Add(fileQueuePanel);
            _grpFile.Controls.Add(outputDirPanel);
            _grpFile.Controls.Add(_dropPanel);

            // 2. Compression Options Group
            GroupBox grpOptions = new GroupBox();
            grpOptions.Text = " 2. 壓縮與減肥選項 ";
            grpOptions.Dock = DockStyle.Top;
            grpOptions.Height = 194;
            grpOptions.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Bold);
            grpOptions.ForeColor = Color.FromArgb(40, 40, 40);

            _chkCleanEmpty = new CheckBox();
            _chkCleanEmpty.Text = "清理多餘空白列與空白儲存格（自動保護合併儲存格）";
            _chkCleanEmpty.Checked = true;
            _chkCleanEmpty.AutoSize = true;
            _chkCleanEmpty.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkCleanEmpty.Location = new Point(14, 24);

            _chkRemoveCalcChain = new CheckBox();
            _chkRemoveCalcChain.Text = "移除運算快取 (calcChain.xml)";
            _chkRemoveCalcChain.Checked = true;
            _chkRemoveCalcChain.AutoSize = true;
            _chkRemoveCalcChain.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkRemoveCalcChain.Location = new Point(375, 24);

            _chkCompressImages = new CheckBox();
            _chkCompressImages.Text = "壓縮內嵌圖片";
            _chkCompressImages.Checked = true;
            _chkCompressImages.AutoSize = true;
            _chkCompressImages.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkCompressImages.Location = new Point(14, 52);
            _chkCompressImages.CheckedChanged += OnCompressImagesChanged;

            Label lblPpi = new Label();
            lblPpi.Text = "解析度:";
            lblPpi.AutoSize = true;
            lblPpi.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            lblPpi.Location = new Point(126, 54);

            _cboTargetPpi = new ComboBox();
            _cboTargetPpi.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboTargetPpi.Font = new Font("Microsoft JhengHei UI", 8.5F, FontStyle.Regular);
            _cboTargetPpi.Location = new Point(176, 50);
            _cboTargetPpi.Width = 178;
            _cboTargetPpi.Items.Add("150 ppi（網頁/螢幕，建議）");
            _cboTargetPpi.Items.Add("96 ppi（電子郵件/極致瘦身）");
            _cboTargetPpi.Items.Add("220 ppi（HD/列印品質）");
            _cboTargetPpi.Items.Add("不限制（保持原解析度）");
            _cboTargetPpi.SelectedIndex = 0;

            Label lblQuality = new Label();
            lblQuality.Text = "JPEG品質:";
            lblQuality.AutoSize = true;
            lblQuality.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            lblQuality.Location = new Point(362, 54);

            _numJpegQuality = new NumericUpDown();
            _numJpegQuality.Minimum = 30;
            _numJpegQuality.Maximum = 95;
            _numJpegQuality.Value = 75;
            _numJpegQuality.Width = 50;
            _numJpegQuality.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _numJpegQuality.Location = new Point(428, 51);

            Label lblMaxDim = new Label();
            lblMaxDim.Text = "最大邊長(px):";
            lblMaxDim.AutoSize = true;
            lblMaxDim.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            lblMaxDim.Location = new Point(488, 54);

            _numMaxImageDim = new NumericUpDown();
            _numMaxImageDim.Minimum = 400;
            _numMaxImageDim.Maximum = 8000;
            _numMaxImageDim.Increment = 100;
            _numMaxImageDim.Value = 1920;
            _numMaxImageDim.Width = 64;
            _numMaxImageDim.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _numMaxImageDim.Location = new Point(576, 51);

            _chkConvertPngToJpeg = new CheckBox();
            _chkConvertPngToJpeg.Text = "將無透明背景的 PNG 自動轉為 JPEG 壓縮（大幅減肥，保留透明 PNG 不變）";
            _chkConvertPngToJpeg.Checked = true;
            _chkConvertPngToJpeg.AutoSize = true;
            _chkConvertPngToJpeg.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkConvertPngToJpeg.Location = new Point(14, 82);

            _chkDeleteCroppedImages = new CheckBox();
            _chkDeleteCroppedImages.Text = "刪除圖片的裁剪區域（永久移除在 Excel 中已裁切隱藏的圖片邊緣資料）";
            _chkDeleteCroppedImages.Checked = true;
            _chkDeleteCroppedImages.AutoSize = true;
            _chkDeleteCroppedImages.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkDeleteCroppedImages.Location = new Point(14, 110);

            _chkMinifyXml = new CheckBox();
            _chkMinifyXml.Text = "移除 XML 冗餘空白字元並使用最高壓縮率重新打包";
            _chkMinifyXml.Checked = true;
            _chkMinifyXml.AutoSize = true;
            _chkMinifyXml.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkMinifyXml.Location = new Point(14, 138);

            _chkDeduplicateImages = new CheckBox();
            _chkDeduplicateImages.Text = "重複圖片自動去重（100% 無損合併相同圖片）";
            _chkDeduplicateImages.Checked = true;
            _chkDeduplicateImages.AutoSize = true;
            _chkDeduplicateImages.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkDeduplicateImages.Location = new Point(14, 166);

            _chkRemovePrinterSettings = new CheckBox();
            _chkRemovePrinterSettings.Text = "移除印表機設定與縮圖快取";
            _chkRemovePrinterSettings.Checked = true;
            _chkRemovePrinterSettings.AutoSize = true;
            _chkRemovePrinterSettings.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _chkRemovePrinterSettings.Location = new Point(375, 166);

            grpOptions.Controls.Add(_chkCleanEmpty);
            grpOptions.Controls.Add(_chkRemoveCalcChain);
            grpOptions.Controls.Add(_chkCompressImages);
            grpOptions.Controls.Add(lblPpi);
            grpOptions.Controls.Add(_cboTargetPpi);
            grpOptions.Controls.Add(lblQuality);
            grpOptions.Controls.Add(_numJpegQuality);
            grpOptions.Controls.Add(lblMaxDim);
            grpOptions.Controls.Add(_numMaxImageDim);
            grpOptions.Controls.Add(_chkConvertPngToJpeg);
            grpOptions.Controls.Add(_chkDeleteCroppedImages);
            grpOptions.Controls.Add(_chkMinifyXml);
            grpOptions.Controls.Add(_chkDeduplicateImages);
            grpOptions.Controls.Add(_chkRemovePrinterSettings);

            // 3. Action Buttons & Progress Panel
            Panel actionPanel = new Panel();
            actionPanel.Dock = DockStyle.Top;
            actionPanel.Height = 82;
            actionPanel.Padding = new Padding(0, 10, 0, 6);

            _btnExecute = new Button();
            _btnExecute.Text = "開始執行壓縮減肥";
            _btnExecute.Size = new Size(190, 38);
            _btnExecute.Location = new Point(0, 10);
            _btnExecute.BackColor = Color.FromArgb(24, 118, 72);
            _btnExecute.ForeColor = Color.White;
            _btnExecute.FlatStyle = FlatStyle.Flat;
            _btnExecute.FlatAppearance.BorderSize = 0;
            _btnExecute.Font = new Font("Microsoft JhengHei UI", 10.5F, FontStyle.Bold);
            _btnExecute.Cursor = Cursors.Hand;
            _btnExecute.Click += OnExecuteClick;

            _btnOpenOutputFolder = new Button();
            _btnOpenOutputFolder.Text = "開啟輸出資料夾";
            _btnOpenOutputFolder.Size = new Size(130, 38);
            _btnOpenOutputFolder.Location = new Point(202, 10);
            _btnOpenOutputFolder.Enabled = false;
            _btnOpenOutputFolder.FlatStyle = FlatStyle.System;
            _btnOpenOutputFolder.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _btnOpenOutputFolder.Click += OnOpenOutputFolderClick;

            _btnOpenLog = new Button();
            _btnOpenLog.Text = "檢視 LOG 紀錄";
            _btnOpenLog.Size = new Size(124, 38);
            _btnOpenLog.Location = new Point(342, 10);
            _btnOpenLog.FlatStyle = FlatStyle.System;
            _btnOpenLog.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _btnOpenLog.Click += OnOpenLogClick;

            _btnClearStatus = new Button();
            _btnClearStatus.Text = "清除顯示框";
            _btnClearStatus.Size = new Size(100, 38);
            _btnClearStatus.Location = new Point(476, 10);
            _btnClearStatus.FlatStyle = FlatStyle.System;
            _btnClearStatus.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _btnClearStatus.Click += OnClearStatusClick;

            _progressBar = new ProgressBar();
            _progressBar.Location = new Point(0, 56);
            _progressBar.Size = new Size(460, 18);
            _progressBar.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _progressBar.Minimum = 0;
            _progressBar.Maximum = 100;

            _lblProgressText = new Label();
            _lblProgressText.Text = "就緒";
            _lblProgressText.Location = new Point(470, 55);
            _lblProgressText.Size = new Size(230, 20);
            _lblProgressText.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _lblProgressText.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _lblProgressText.ForeColor = Color.FromArgb(70, 70, 70);

            actionPanel.Controls.Add(_btnExecute);
            actionPanel.Controls.Add(_btnOpenOutputFolder);
            actionPanel.Controls.Add(_btnOpenLog);
            actionPanel.Controls.Add(_btnClearStatus);
            actionPanel.Controls.Add(_progressBar);
            actionPanel.Controls.Add(_lblProgressText);

            // 4. Summary Banner (Result Highlight)
            _summaryBanner = new Panel();
            _summaryBanner.Dock = DockStyle.Top;
            _summaryBanner.Height = 56;
            _summaryBanner.BackColor = Color.FromArgb(232, 238, 245);
            _summaryBanner.BorderStyle = BorderStyle.FixedSingle;
            _summaryBanner.Padding = new Padding(12, 6, 12, 6);

            _lblSummaryTitle = new Label();
            _lblSummaryTitle.Text = "執行結果摘要：尚未執行";
            _lblSummaryTitle.Dock = DockStyle.Top;
            _lblSummaryTitle.Height = 22;
            _lblSummaryTitle.Font = new Font("Microsoft JhengHei UI", 10F, FontStyle.Bold);
            _lblSummaryTitle.ForeColor = Color.FromArgb(40, 60, 90);

            _lblSummaryDetail = new Label();
            _lblSummaryDetail.Text = "選擇 Excel 檔案並點擊「開始執行壓縮減肥」，此處將顯示減肥比例與執行結果。";
            _lblSummaryDetail.Dock = DockStyle.Fill;
            _lblSummaryDetail.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);
            _lblSummaryDetail.ForeColor = Color.FromArgb(70, 80, 95);

            _summaryBanner.Controls.Add(_lblSummaryDetail);
            _summaryBanner.Controls.Add(_lblSummaryTitle);

            // 5. Status & Execution Detail Display Box
            GroupBox grpStatus = new GroupBox();
            grpStatus.Text = " 3. 執行狀況與減肥紀錄顯示框 ";
            grpStatus.Dock = DockStyle.Fill;
            grpStatus.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Bold);
            grpStatus.ForeColor = Color.FromArgb(40, 40, 40);
            grpStatus.Padding = new Padding(8);

            _rtbStatus = new RichTextBox();
            _rtbStatus.Dock = DockStyle.Fill;
            _rtbStatus.ReadOnly = true;
            _rtbStatus.BackColor = Color.White;
            _rtbStatus.BorderStyle = BorderStyle.FixedSingle;
            _rtbStatus.Font = new Font("Consolas", 9.5F, FontStyle.Regular);
            _rtbStatus.WordWrap = true;
            _rtbStatus.ScrollBars = RichTextBoxScrollBars.Vertical;

            grpStatus.Controls.Add(_rtbStatus);

            // Spacers for visual breathing room
            Panel sp1 = new Panel { Dock = DockStyle.Top, Height = 8 };
            Panel sp2 = new Panel { Dock = DockStyle.Top, Height = 6 };
            Panel sp3 = new Panel { Dock = DockStyle.Top, Height = 8 };

            // Add in reverse Dock.Top order (Fill first, then Top from bottom to top)
            mainPanel.Controls.Add(grpStatus);
            mainPanel.Controls.Add(sp3);
            mainPanel.Controls.Add(_summaryBanner);
            mainPanel.Controls.Add(sp2);
            mainPanel.Controls.Add(actionPanel);
            mainPanel.Controls.Add(grpOptions);
            mainPanel.Controls.Add(sp1);
            mainPanel.Controls.Add(_grpFile);

            // Footer Panel (bottom-left credit)
            Panel footerPanel = new Panel();
            footerPanel.Dock = DockStyle.Bottom;
            footerPanel.Height = 24;
            footerPanel.BackColor = Color.FromArgb(238, 241, 245);
            footerPanel.Padding = new Padding(12, 0, 12, 0);

            Label lblCredit = new Label();
            lblCredit.Text = "by ㄚ龍ㄟ唉製作";
            lblCredit.Dock = DockStyle.Left;
            lblCredit.AutoSize = true;
            lblCredit.TextAlign = ContentAlignment.MiddleLeft;
            lblCredit.Font = new Font("Microsoft JhengHei UI", 8.5F, FontStyle.Regular);
            lblCredit.ForeColor = Color.FromArgb(100, 108, 118);
            lblCredit.Padding = new Padding(0, 4, 0, 0);

            footerPanel.Controls.Add(lblCredit);

            // Top MenuStrip ("說明(H)")
            MenuStrip menuStrip = new MenuStrip();
            menuStrip.Dock = DockStyle.Top;
            menuStrip.BackColor = Color.White;
            menuStrip.Font = new Font("Microsoft JhengHei UI", 9F, FontStyle.Regular);

            ToolStripMenuItem helpMenu = new ToolStripMenuItem("說明(&H)");
            ToolStripMenuItem aboutItem = new ToolStripMenuItem("使用說明與取得位置(&U)...");
            aboutItem.Click += OnHelpAboutClick;

            ToolStripMenuItem repoItem = new ToolStripMenuItem("前往 GitHub 專案首頁（含完整說明）(&G)");
            repoItem.Click += (s, e) => OpenSafeUrl(GitHubRepoUrl);

            ToolStripMenuItem releaseItem = new ToolStripMenuItem("下載最新版 (GitHub Releases)(&R)");
            releaseItem.Click += (s, e) => OpenSafeUrl(GitHubReleasesUrl);

            helpMenu.DropDownItems.Add(aboutItem);
            helpMenu.DropDownItems.Add(new ToolStripSeparator());
            helpMenu.DropDownItems.Add(repoItem);
            helpMenu.DropDownItems.Add(releaseItem);
            menuStrip.Items.Add(helpMenu);

            MainMenuStrip = menuStrip;

            Controls.Add(mainPanel);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
            Controls.Add(menuStrip);
        }

        private void OnHelpAboutClick(object sender, EventArgs e)
        {
            using (Form dlg = new Form())
            {
                dlg.Text = "使用說明與取得位置 - EXCEL減肥壓縮工具 ver1.1";
                dlg.Size = new Size(560, 420);
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false;
                dlg.MinimizeBox = false;
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = Color.White;
                dlg.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
                dlg.Icon = Icon;

                Label lblHeader = new Label();
                lblHeader.Text = "EXCEL減肥壓縮工具 ver1.1";
                lblHeader.Font = new Font("Microsoft JhengHei UI", 13F, FontStyle.Bold);
                lblHeader.ForeColor = Color.FromArgb(24, 90, 58);
                lblHeader.AutoSize = true;
                lblHeader.Location = new Point(20, 16);

                Label lblDesc = new Label();
                lblDesc.Text =
                    "【快速使用方式】\r\n" +
                    "1. 將一或多個 Excel 檔案（.xlsx / .xlsm）或資料夾直接拖曳進視窗，或點「瀏覽新增...」複選。\r\n" +
                    "2. 確認減肥選項（空白格清理、圖片壓縮/轉JPEG、刪除裁剪區、重複圖片去重、印表機設定清理）。\r\n" +
                    "3. 預設於原檔同資料夾另存 _compressed 新檔（亦可勾選指定輸出資料夾），絕不破壞原檔。\r\n" +
                    "4. 點擊「開始執行壓縮減肥」，完成後可查看減肥比例與每日 LOG 紀錄。\r\n\r\n" +
                    "【程式取得位置與完整文件（GitHub）】";
                lblDesc.Location = new Point(20, 50);
                lblDesc.Size = new Size(505, 165);
                lblDesc.ForeColor = Color.FromArgb(50, 50, 50);

                Label lblRepoCaption = new Label();
                lblRepoCaption.Text = "專案首頁與說明：";
                lblRepoCaption.AutoSize = true;
                lblRepoCaption.Location = new Point(20, 224);

                LinkLabel lnkRepo = new LinkLabel();
                lnkRepo.Text = GitHubRepoUrl;
                lnkRepo.AutoSize = true;
                lnkRepo.Location = new Point(132, 224);
                lnkRepo.LinkClicked += (s, args) => OpenSafeUrl(GitHubRepoUrl);

                Label lblRelCaption = new Label();
                lblRelCaption.Text = "執行檔下載頁：";
                lblRelCaption.AutoSize = true;
                lblRelCaption.Location = new Point(20, 254);

                LinkLabel lnkRel = new LinkLabel();
                lnkRel.Text = GitHubReleasesUrl;
                lnkRel.AutoSize = true;
                lnkRel.Location = new Point(132, 254);
                lnkRel.LinkClicked += (s, args) => OpenSafeUrl(GitHubReleasesUrl);

                Label lblAuthor = new Label();
                lblAuthor.Text = "by ㄚ龍ㄟ唉製作";
                lblAuthor.ForeColor = Color.Gray;
                lblAuthor.AutoSize = true;
                lblAuthor.Location = new Point(20, 300);

                Button btnCopyUrl = new Button();
                btnCopyUrl.Text = "複製 GitHub 網址";
                btnCopyUrl.Size = new Size(135, 32);
                btnCopyUrl.Location = new Point(280, 330);
                btnCopyUrl.FlatStyle = FlatStyle.System;
                btnCopyUrl.Click += (s, args) =>
                {
                    Clipboard.SetText(GitHubRepoUrl);
                    MessageBox.Show(dlg, "已複製 GitHub 網址：\n" + GitHubRepoUrl, "已複製", MessageBoxButtons.OK, MessageBoxIcon.Information);
                };

                Button btnClose = new Button();
                btnClose.Text = "關閉";
                btnClose.Size = new Size(96, 32);
                btnClose.Location = new Point(425, 330);
                btnClose.FlatStyle = FlatStyle.System;
                btnClose.DialogResult = DialogResult.OK;

                dlg.Controls.Add(lblHeader);
                dlg.Controls.Add(lblDesc);
                dlg.Controls.Add(lblRepoCaption);
                dlg.Controls.Add(lnkRepo);
                dlg.Controls.Add(lblRelCaption);
                dlg.Controls.Add(lnkRel);
                dlg.Controls.Add(lblAuthor);
                dlg.Controls.Add(btnCopyUrl);
                dlg.Controls.Add(btnClose);
                dlg.AcceptButton = btnClose;

                dlg.ShowDialog(this);
            }
        }

        private void OpenSafeUrl(string url)
        {
            if (string.IsNullOrEmpty(url) || !url.StartsWith("https://github.com/coffeedo-hi/ExcelSlimmer", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }
            try
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                _logger.LogError("開啟網頁連結失敗：" + url, ex);
                MessageBox.Show(this, "無法開啟瀏覽器：" + ex.Message, "錯誤", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnCompressImagesChanged(object sender, EventArgs e)
        {
            _cboTargetPpi.Enabled = _chkCompressImages.Checked;
            _chkConvertPngToJpeg.Enabled = _chkCompressImages.Checked;
            _numJpegQuality.Enabled = _chkCompressImages.Checked;
            _numMaxImageDim.Enabled = _chkCompressImages.Checked;
        }

        private int GetSelectedTargetPpi()
        {
            switch (_cboTargetPpi.SelectedIndex)
            {
                case 0: return 150;
                case 1: return 96;
                case 2: return 220;
                default: return 0;
            }
        }

        private void OnFormDragEnter(object sender, DragEventArgs e)
        {
            if (_isRunning)
            {
                e.Effect = DragDropEffects.None;
                return;
            }

            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effect = DragDropEffects.Copy;
                _dropPanel.BackColor = Color.FromArgb(204, 236, 218);
                _lblDropHint.Text = "放開滑鼠即可載入所有 Excel 檔案！";
            }
            else
            {
                e.Effect = DragDropEffects.None;
            }
        }

        private void OnFormDragLeave(object sender, EventArgs e)
        {
            ResetDropZoneVisual();
        }

        private void OnFormDragDrop(object sender, DragEventArgs e)
        {
            ResetDropZoneVisual();
            if (_isRunning) return;

            string[] droppedPaths = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (droppedPaths != null && droppedPaths.Length > 0)
            {
                AddFilesToQueue(droppedPaths, "拖曳載入");
            }
        }

        private void ResetDropZoneVisual()
        {
            _dropPanel.BackColor = Color.FromArgb(236, 246, 240);
            _lblDropHint.Text = "將一或多個 Excel 檔案 (.xlsx / .xlsm) 拖曳到此處，或點擊右側「瀏覽新增...」複選";
        }

        private void OnBrowseClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "選擇要壓縮減肥的 Excel 檔案（可複選）";
                ofd.Filter = "Excel 活頁簿 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有檔案 (*.*)|*.*";
                ofd.CheckFileExists = true;
                ofd.Multiselect = true;
                if (ofd.ShowDialog(this) == DialogResult.OK && ofd.FileNames.Length > 0)
                {
                    AddFilesToQueue(ofd.FileNames, "瀏覽選取");
                }
            }
        }

        private void OnRemoveSelectedClick(object sender, EventArgs e)
        {
            if (_isRunning || _lstFiles.SelectedIndices.Count == 0) return;

            List<int> indices = new List<int>();
            foreach (int idx in _lstFiles.SelectedIndices)
            {
                indices.Add(idx);
            }
            indices.Sort();

            for (int i = indices.Count - 1; i >= 0; i--)
            {
                int idx = indices[i];
                QueuedFileItem item = _lstFiles.Items[idx] as QueuedFileItem;
                if (item != null)
                {
                    _queuedFileSet.Remove(item.FullPath);
                }
                _lstFiles.Items.RemoveAt(idx);
            }

            UpdateFileQueueStatus();
        }

        private void OnClearFilesClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            _lstFiles.Items.Clear();
            _queuedFileSet.Clear();
            UpdateFileQueueStatus();
            AppendStatus(string.Format("[{0:HH:mm:ss}] 已清空待處理檔案清單。", DateTime.Now), Color.Gray, false);
        }

        private void OnFileListKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Delete)
            {
                OnRemoveSelectedClick(sender, EventArgs.Empty);
                e.Handled = true;
            }
        }

        private void UpdateFileQueueStatus()
        {
            int count = _lstFiles.Items.Count;
            _grpFile.Text = string.Format(" 1. 選擇或拖曳 Excel 檔案（支援同時多檔拖曳，目前 {0} 個檔案） ", count);
            _btnRemoveSelected.Enabled = !_isRunning && count > 0;
            _btnClearFiles.Enabled = !_isRunning && count > 0;
        }

        private void AddFilesToQueue(IEnumerable<string> inputPaths, string sourceMethod)
        {
            List<string> candidateFiles = new List<string>();
            foreach (string rawPath in inputPaths)
            {
                if (string.IsNullOrWhiteSpace(rawPath)) continue;
                string trimmed = rawPath.Trim().Trim('"');

                try
                {
                    if (Directory.Exists(trimmed))
                    {
                        string[] dirFiles = Directory.GetFiles(trimmed);
                        foreach (string df in dirFiles)
                        {
                            string ext = Path.GetExtension(df).ToLowerInvariant();
                            if (ext == ".xlsx" || ext == ".xlsm")
                            {
                                candidateFiles.Add(df);
                            }
                        }
                    }
                    else
                    {
                        candidateFiles.Add(trimmed);
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogWarning(string.Format("讀取路徑失敗 ({0})：{1}", trimmed, ex.Message));
                }
            }

            int addedCount = 0;
            int skippedDupCount = 0;
            int skippedUnsupportedCount = 0;

            foreach (string path in candidateFiles)
            {
                string fullPath;
                try
                {
                    fullPath = Path.GetFullPath(path);
                }
                catch
                {
                    skippedUnsupportedCount++;
                    continue;
                }

                if (!File.Exists(fullPath))
                {
                    AppendStatus(string.Format("[{0:HH:mm:ss}] 警告：路徑不存在 -> {1}", DateTime.Now, fullPath), Color.DarkOrange, false);
                    _logger.LogWarning(string.Format("使用者透過[{0}]載入不存在之路徑：{1}", sourceMethod, fullPath));
                    continue;
                }

                string ext = Path.GetExtension(fullPath).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xlsm")
                {
                    skippedUnsupportedCount++;
                    _logger.LogWarning(string.Format("略過不支援格式 ({0})：{1}", ext, fullPath));
                    continue;
                }

                if (_queuedFileSet.Contains(fullPath))
                {
                    skippedDupCount++;
                    continue;
                }

                FileInfo fi = new FileInfo(fullPath);
                QueuedFileItem item = new QueuedFileItem
                {
                    FullPath = fullPath,
                    DisplayText = string.Format("{0}  ({1})  -  {2}",
                        fi.Name, ExcelCompressor.FormatBytes(fi.Length), fullPath)
                };

                _queuedFileSet.Add(fullPath);
                _lstFiles.Items.Add(item);
                addedCount++;

                _logger.LogInfo(string.Format("使用者透過[{0}]加入檔案：{1} ({2})",
                    sourceMethod, fullPath, ExcelCompressor.FormatBytes(fi.Length)));
            }

            UpdateFileQueueStatus();

            if (addedCount > 0)
            {
                AppendStatus(string.Format("[{0:HH:mm:ss}] 透過[{1}]新增 {2} 個 Excel 檔案（清單共 {3} 個）。",
                    DateTime.Now, sourceMethod, addedCount, _lstFiles.Items.Count), Color.FromArgb(30, 80, 140), false);
            }
            if (skippedDupCount > 0)
            {
                AppendStatus(string.Format("[{0:HH:mm:ss}] 已自動略過 {1} 個重複檔案。", DateTime.Now, skippedDupCount), Color.Gray, false);
            }
            if (skippedUnsupportedCount > 0)
            {
                AppendStatus(string.Format("[{0:HH:mm:ss}] 已略過 {1} 個非 .xlsx / .xlsm 格式檔案。", DateTime.Now, skippedUnsupportedCount), Color.DarkOrange, false);
            }
        }

        private void OnCustomOutputDirChanged(object sender, EventArgs e)
        {
            bool custom = _chkCustomOutputDir.Checked;
            _btnBrowseOutputDir.Enabled = custom && !_isRunning;
            _txtOutputDir.Enabled = custom && !_isRunning;
            if (!custom)
            {
                _txtOutputDir.Text = "（預設：與各原始檔案相同資料夾）";
            }
            else if (string.IsNullOrWhiteSpace(_txtOutputDir.Text) || _txtOutputDir.Text.StartsWith("（預設"))
            {
                _txtOutputDir.Text = "";
                OnBrowseOutputDirClick(sender, e);
            }
        }

        private void OnBrowseOutputDirClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                fbd.Description = "選擇統一儲存壓縮後 Excel 檔案的資料夾";
                fbd.ShowNewFolderButton = true;
                if (Directory.Exists(_txtOutputDir.Text))
                {
                    fbd.SelectedPath = _txtOutputDir.Text;
                }
                if (fbd.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(fbd.SelectedPath))
                {
                    _txtOutputDir.Text = fbd.SelectedPath;
                    _logger.LogInfo("使用者設定自訂輸出資料夾：" + fbd.SelectedPath);
                }
                else if (string.IsNullOrWhiteSpace(_txtOutputDir.Text))
                {
                    _chkCustomOutputDir.Checked = false;
                }
            }
        }

        private async void OnExecuteClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            if (_lstFiles.Items.Count == 0)
            {
                MessageBox.Show(this, "請先選擇或拖曳至少一個 Excel 檔案 (.xlsx / .xlsm)！", "尚未選擇檔案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _logger.LogWarning("使用者點擊執行，但待處理清單為空。");
                return;
            }

            string customOutputDir = null;
            if (_chkCustomOutputDir.Checked)
            {
                string dir = _txtOutputDir.Text.Trim();
                if (string.IsNullOrEmpty(dir) || dir.StartsWith("（預設"))
                {
                    MessageBox.Show(this, "已勾選「指定輸出資料夾」，請先選擇有效的輸出資料夾！", "未指定輸出資料夾", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                customOutputDir = dir;
            }

            List<string> filesToProcess = new List<string>();
            foreach (object obj in _lstFiles.Items)
            {
                QueuedFileItem item = obj as QueuedFileItem;
                if (item != null)
                {
                    filesToProcess.Add(item.FullPath);
                }
            }

            CompressionOptions options = new CompressionOptions
            {
                CleanEmptyRowsAndCells = _chkCleanEmpty.Checked,
                CompressImages = _chkCompressImages.Checked,
                DeleteCroppedImageAreas = _chkDeleteCroppedImages.Checked,
                ConvertOpaquePngToJpeg = _chkConvertPngToJpeg.Checked,
                DeduplicateImages = _chkDeduplicateImages.Checked,
                TargetPpi = GetSelectedTargetPpi(),
                JpegQuality = (int)_numJpegQuality.Value,
                MaxImageDimension = (int)_numMaxImageDim.Value,
                RemoveCalcChain = _chkRemoveCalcChain.Checked,
                RemovePrinterSettingsAndThumbnails = _chkRemovePrinterSettings.Checked,
                MinifyXml = _chkMinifyXml.Checked,
                OutputDirectory = customOutputDir
            };

            int totalFiles = filesToProcess.Count;
            SetRunningState(true);
            _progressBar.Value = 0;
            _lblProgressText.Text = "準備中...";
            UpdateSummaryBanner(Color.FromArgb(255, 248, 225), Color.FromArgb(140, 95, 10),
                string.Format("執行中（共 {0} 個檔案）...", totalFiles),
                "正在批次處理 Excel 檔案，請稍候（原檔不會被修改）...");

            _logger.LogInfo(string.Format("========== 開始批次執行壓縮減肥（共 {0} 個檔案）==========", totalFiles));
            AppendStatus(string.Format("[{0:HH:mm:ss}] 開始批次執行壓縮（共 {1} 個檔案）：", DateTime.Now, totalFiles),
                Color.FromArgb(24, 90, 58), true);

            int successCount = 0;
            int failCount = 0;
            long totalOriginalBytes = 0;
            long totalCompressedBytes = 0;
            Stopwatch batchSw = Stopwatch.StartNew();

            for (int i = 0; i < totalFiles; i++)
            {
                string inputPath = filesToProcess[i];
                string fileName = Path.GetFileName(inputPath);
                int currentIdx = i;

                AppendStatus(string.Format("▶ [{0}/{1}] 處理中：{2}", i + 1, totalFiles, fileName),
                    Color.FromArgb(30, 80, 140), true);

                Action<int, string> progressCallback = (percent, msg) =>
                {
                    if (IsDisposed) return;
                    BeginInvoke((Action)(() =>
                    {
                        int overallPct = (int)(((currentIdx + (Math.Max(0, Math.Min(100, percent)) / 100.0)) / totalFiles) * 100.0);
                        _progressBar.Value = Math.Max(0, Math.Min(100, overallPct));
                        _lblProgressText.Text = string.Format("[{0}/{1}] {2} - {3}", currentIdx + 1, totalFiles, fileName, msg);
                    }));
                };

                CompressionResult result = await Task.Run(() => _compressor.Compress(inputPath, options, progressCallback));

                if (result.Success)
                {
                    successCount++;
                    totalOriginalBytes += result.OriginalBytes;
                    totalCompressedBytes += result.CompressedBytes;
                    _lastOutputPath = result.OutputPath;
                    _btnOpenOutputFolder.Enabled = true;

                    string savedStr = ExcelCompressor.FormatBytes(result.SavedBytes);
                    string origStr = ExcelCompressor.FormatBytes(result.OriginalBytes);
                    string newStr = ExcelCompressor.FormatBytes(result.CompressedBytes);

                    AppendStatus(string.Format("  ✔ 成功：{0} → {1}（減少 {2} / {3:F2}%，耗時 {4:F2}s）",
                        origStr, newStr, savedStr, result.SavedPercent, result.Elapsed.TotalSeconds),
                        Color.FromArgb(20, 120, 60), true);
                    AppendStatus(string.Format("    明細：掃描 {0} 工作表｜移除 {1:N0} 空白列、{2:N0} 空白格｜去重 {3} 圖片（省 {4}）｜刪除 {5} 裁剪區（省 {6}）｜壓縮 {7} 圖片（省 {8}，{9} PNG轉JPEG）｜移除印表/縮圖：{10}｜移除運算快取：{11}",
                        result.SheetsProcessed,
                        result.EmptyRowsRemoved,
                        result.EmptyCellsRemoved,
                        result.DuplicateImagesRemoved,
                        ExcelCompressor.FormatBytes(result.DuplicateImageBytesSaved),
                        result.ImagesCropped,
                        ExcelCompressor.FormatBytes(result.CroppedBytesSaved),
                        result.ImagesCompressed,
                        ExcelCompressor.FormatBytes(result.ImageBytesSaved),
                        result.PngConvertedToJpeg,
                        result.PrinterSettingsAndThumbnailsRemoved,
                        result.CalcChainRemoved ? "是" : "否"), Color.FromArgb(70, 70, 70), false);
                    AppendStatus(string.Format("    另存新檔：{0}", result.OutputPath), Color.FromArgb(30, 80, 140), false);
                    if (result.HasVbaMacros)
                    {
                        AppendStatus("    ⚠ 安全提示：此檔案為含巨集活頁簿 (.xlsm)，已原封保留 VBA 巨集，請確認檔案來源可信。", Color.DarkOrange, false);
                    }
                }
                else
                {
                    failCount++;
                    AppendStatus("  ✘ 失敗：" + result.ErrorMessage, Color.FromArgb(185, 30, 30), true);
                }
            }

            batchSw.Stop();
            SetRunningState(false);
            _progressBar.Value = 100;
            _lblProgressText.Text = string.Format("批次完成（成功 {0} / 失敗 {1}）", successCount, failCount);

            long totalSavedBytes = totalOriginalBytes - totalCompressedBytes;
            double totalSavedPct = totalOriginalBytes > 0 ? ((double)totalSavedBytes / totalOriginalBytes) * 100.0 : 0.0;
            string totalOrigStr = ExcelCompressor.FormatBytes(totalOriginalBytes);
            string totalNewStr = ExcelCompressor.FormatBytes(totalCompressedBytes);
            string totalSavedStr = ExcelCompressor.FormatBytes(totalSavedBytes);

            if (failCount == 0 && successCount > 0)
            {
                UpdateSummaryBanner(
                    Color.FromArgb(228, 247, 234),
                    Color.FromArgb(20, 108, 60),
                    totalFiles == 1
                        ? string.Format("執行成功！成功減肥 {0}（減少 {1:F2}%）", totalSavedStr, totalSavedPct)
                        : string.Format("批次執行成功（共 {0} 個檔案）！總計減肥 {1}（減少 {2:F2}%）", successCount, totalSavedStr, totalSavedPct),
                    string.Format("原始總計：{0}  →  壓縮後總計：{1}  |  總耗時：{2:F2} 秒", totalOrigStr, totalNewStr, batchSw.Elapsed.TotalSeconds));
            }
            else if (successCount > 0)
            {
                UpdateSummaryBanner(
                    Color.FromArgb(255, 244, 224),
                    Color.FromArgb(160, 90, 10),
                    string.Format("批次部分完成：成功 {0} 筆、失敗 {1} 筆（成功檔案共減肥 {2} / {3:F2}%）",
                        successCount, failCount, totalSavedStr, totalSavedPct),
                    string.Format("原始：{0}  →  壓縮後：{1}  |  請查看下方顯示框與 LOG 了解失敗原因", totalOrigStr, totalNewStr));
            }
            else
            {
                UpdateSummaryBanner(
                    Color.FromArgb(253, 235, 235),
                    Color.FromArgb(175, 35, 35),
                    string.Format("執行失敗（共 {0} 筆皆失敗）！", failCount),
                    "請查看下方執行狀況顯示框或點擊「檢視 LOG 紀錄」確認失敗原因。");
            }

            _logger.LogInfo(string.Format(
                "========== 批次執行結束：成功 {0} 筆、失敗 {1} 筆 | 總原始：{2} -> 總壓縮後：{3} | 總減少：{4} ({5:F2}%) | 總耗時：{6:F2} 秒 ==========",
                successCount, failCount, totalOrigStr, totalNewStr, totalSavedStr, totalSavedPct, batchSw.Elapsed.TotalSeconds));

            AppendStatus(string.Format("■ 批次總結：成功 {0} 筆、失敗 {1} 筆｜總減肥：{2}（{3:F2}%）｜總耗時：{4:F2} 秒",
                successCount, failCount, totalSavedStr, totalSavedPct, batchSw.Elapsed.TotalSeconds),
                failCount == 0 ? Color.FromArgb(20, 120, 60) : Color.DarkOrange, true);
            AppendStatus("----------------------------------------------------------------", Color.Silver, false);
        }

        private void OnOpenOutputFolderClick(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_lastOutputPath)) return;

            try
            {
                string fullPath = Path.GetFullPath(_lastOutputPath);
                if (fullPath.IndexOf('"') >= 0)
                {
                    throw new InvalidOperationException("檔案路徑包含無效字元。");
                }

                if (File.Exists(fullPath))
                {
                    ProcessStartInfo psi = new ProcessStartInfo("explorer.exe");
                    psi.Arguments = "/select,\"" + fullPath + "\"";
                    psi.UseShellExecute = false;
                    Process.Start(psi);
                }
                else
                {
                    string dir = Path.GetDirectoryName(fullPath);
                    if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                    {
                        ProcessStartInfo psi = new ProcessStartInfo("explorer.exe");
                        psi.Arguments = "\"" + dir + "\"";
                        psi.UseShellExecute = false;
                        Process.Start(psi);
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.LogError("開啟輸出資料夾失敗", ex);
                MessageBox.Show(this, "無法開啟資料夾：" + ex.Message, "錯誤", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnOpenLogClick(object sender, EventArgs e)
        {
            try
            {
                string logFile = Path.GetFullPath(_logger.CurrentLogFilePath);
                if (File.Exists(logFile))
                {
                    Process.Start(new ProcessStartInfo(logFile) { UseShellExecute = true });
                }
                else
                {
                    string dir = Path.GetDirectoryName(logFile);
                    if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir) && dir.IndexOf('"') < 0)
                    {
                        ProcessStartInfo psi = new ProcessStartInfo("explorer.exe");
                        psi.Arguments = "\"" + dir + "\"";
                        psi.UseShellExecute = false;
                        Process.Start(psi);
                    }
                    else
                    {
                        MessageBox.Show(this, "目前尚未產生 LOG 檔案。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                _logger.LogError("開啟 LOG 檔案失敗", ex);
                MessageBox.Show(this, "無法開啟 LOG 檔案：" + ex.Message, "錯誤", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnClearStatusClick(object sender, EventArgs e)
        {
            _rtbStatus.Clear();
        }

        private void SetRunningState(bool running)
        {
            _isRunning = running;
            _btnExecute.Enabled = !running;
            _btnBrowse.Enabled = !running;
            _lstFiles.Enabled = !running;
            _btnRemoveSelected.Enabled = !running && _lstFiles.Items.Count > 0;
            _btnClearFiles.Enabled = !running && _lstFiles.Items.Count > 0;
            _chkCleanEmpty.Enabled = !running;
            _chkCompressImages.Enabled = !running;
            _chkDeleteCroppedImages.Enabled = !running;
            _chkDeduplicateImages.Enabled = !running;
            _chkRemovePrinterSettings.Enabled = !running;
            _chkCustomOutputDir.Enabled = !running;
            _txtOutputDir.Enabled = !running && _chkCustomOutputDir.Checked;
            _btnBrowseOutputDir.Enabled = !running && _chkCustomOutputDir.Checked;
            _cboTargetPpi.Enabled = !running && _chkCompressImages.Checked;
            _chkConvertPngToJpeg.Enabled = !running && _chkCompressImages.Checked;
            _numJpegQuality.Enabled = !running && _chkCompressImages.Checked;
            _numMaxImageDim.Enabled = !running && _chkCompressImages.Checked;
            _chkRemoveCalcChain.Enabled = !running;
            _chkMinifyXml.Enabled = !running;
            _btnExecute.Text = running ? "壓縮處理中..." : "開始執行壓縮減肥";
        }

        private void UpdateSummaryBanner(Color backColor, Color titleColor, string title, string detail)
        {
            _summaryBanner.BackColor = backColor;
            _lblSummaryTitle.ForeColor = titleColor;
            _lblSummaryTitle.Text = title;
            _lblSummaryDetail.Text = detail;
        }

        private void AppendStatus(string text, Color color, bool bold)
        {
            if (_rtbStatus.IsDisposed) return;

            _rtbStatus.SelectionStart = _rtbStatus.TextLength;
            _rtbStatus.SelectionLength = 0;
            _rtbStatus.SelectionColor = color;
            _rtbStatus.SelectionFont = new Font(_rtbStatus.Font, bold ? FontStyle.Bold : FontStyle.Regular);
            _rtbStatus.AppendText(text + Environment.NewLine);
            _rtbStatus.SelectionColor = _rtbStatus.ForeColor;
            _rtbStatus.ScrollToCaret();
        }
    }
}
