using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ExcelSlimmer
{
    public class MainForm : Form
    {
        private readonly AppLogger _logger;
        private readonly ExcelCompressor _compressor;

        private Panel _dropPanel;
        private Label _lblDropHint;
        private TextBox _txtFilePath;
        private Button _btnBrowse;

        private CheckBox _chkCleanEmpty;
        private CheckBox _chkCompressImages;
        private CheckBox _chkDeleteCroppedImages;
        private CheckBox _chkConvertPngToJpeg;
        private ComboBox _cboTargetPpi;
        private NumericUpDown _numJpegQuality;
        private NumericUpDown _numMaxImageDim;
        private CheckBox _chkRemoveCalcChain;
        private CheckBox _chkMinifyXml;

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

            _logger.LogInfo("應用程式已啟動 (EXCEL減肥壓縮工具 ver1.0)。");
            AppendStatus("歡迎使用 EXCEL減肥壓縮工具 ver1.0！", Color.FromArgb(30, 80, 140), true);
            AppendStatus("• 請點擊「瀏覽...」選擇 Excel 檔案，或直接將 .xlsx / .xlsm 檔案拖曳到視窗中。", Color.FromArgb(70, 70, 70), false);
            AppendStatus("• 執行後會自動另存新檔（檔名加上 _compressed），絕不覆蓋或破壞原始檔案。", Color.FromArgb(70, 70, 70), false);
            AppendStatus("• LOG 紀錄位置：" + _logger.CurrentLogFilePath
                + (_logger.UsingFallbackDirectory ? "（程式目錄無寫入權限，已自動改存本機資料夾）" : ""), Color.Gray, false);
            AppendStatus("----------------------------------------------------------------", Color.Silver, false);
        }

        private void InitializeUI()
        {
            Text = "EXCEL減肥壓縮工具 ver1.0";
            Size = new Size(760, 730);
            MinimumSize = new Size(700, 670);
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
            lblTitle.Text = "EXCEL減肥壓縮工具 ver1.0";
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

            // 1. Drop Zone + File Input Group
            GroupBox grpFile = new GroupBox();
            grpFile.Text = " 1. 選擇或拖曳 Excel 檔案 ";
            grpFile.Dock = DockStyle.Top;
            grpFile.Height = 132;
            grpFile.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Bold);
            grpFile.ForeColor = Color.FromArgb(40, 40, 40);
            grpFile.Padding = new Padding(12, 8, 12, 10);

            _dropPanel = new Panel();
            _dropPanel.Dock = DockStyle.Top;
            _dropPanel.Height = 52;
            _dropPanel.BackColor = Color.FromArgb(236, 246, 240);
            _dropPanel.BorderStyle = BorderStyle.FixedSingle;
            _dropPanel.AllowDrop = true;
            _dropPanel.DragEnter += OnFormDragEnter;
            _dropPanel.DragDrop += OnFormDragDrop;
            _dropPanel.DragLeave += OnFormDragLeave;

            _lblDropHint = new Label();
            _lblDropHint.Text = "將 Excel 檔案 (.xlsx / .xlsm) 拖曳到此處，或使用下方「瀏覽...」按鈕選擇";
            _lblDropHint.Dock = DockStyle.Fill;
            _lblDropHint.TextAlign = ContentAlignment.MiddleCenter;
            _lblDropHint.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _lblDropHint.ForeColor = Color.FromArgb(24, 90, 58);
            _lblDropHint.Cursor = Cursors.Hand;
            _lblDropHint.Click += OnBrowseClick;
            _dropPanel.Controls.Add(_lblDropHint);

            Panel fileRowPanel = new Panel();
            fileRowPanel.Dock = DockStyle.Bottom;
            fileRowPanel.Height = 36;
            fileRowPanel.Padding = new Padding(0, 6, 0, 0);

            _btnBrowse = new Button();
            _btnBrowse.Text = "瀏覽...";
            _btnBrowse.Dock = DockStyle.Right;
            _btnBrowse.Width = 96;
            _btnBrowse.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _btnBrowse.BackColor = Color.White;
            _btnBrowse.FlatStyle = FlatStyle.System;
            _btnBrowse.Click += OnBrowseClick;

            Panel spacerFile = new Panel();
            spacerFile.Dock = DockStyle.Right;
            spacerFile.Width = 8;

            _txtFilePath = new TextBox();
            _txtFilePath.Dock = DockStyle.Fill;
            _txtFilePath.Font = new Font("Microsoft JhengHei UI", 9.5F, FontStyle.Regular);
            _txtFilePath.AllowDrop = true;
            _txtFilePath.DragEnter += OnFormDragEnter;
            _txtFilePath.DragDrop += OnFormDragDrop;

            fileRowPanel.Controls.Add(_txtFilePath);
            fileRowPanel.Controls.Add(spacerFile);
            fileRowPanel.Controls.Add(_btnBrowse);

            grpFile.Controls.Add(fileRowPanel);
            grpFile.Controls.Add(_dropPanel);

            // 2. Compression Options Group
            GroupBox grpOptions = new GroupBox();
            grpOptions.Text = " 2. 壓縮與減肥選項 ";
            grpOptions.Dock = DockStyle.Top;
            grpOptions.Height = 168;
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
            mainPanel.Controls.Add(grpFile);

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

            Controls.Add(mainPanel);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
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
                _lblDropHint.Text = "放開滑鼠即可載入此 Excel 檔案！";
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

            string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files != null && files.Length > 0)
            {
                string file = files[0];
                SetSelectedFile(file, "拖曳載入");
            }
        }

        private void ResetDropZoneVisual()
        {
            _dropPanel.BackColor = Color.FromArgb(236, 246, 240);
            _lblDropHint.Text = "將 Excel 檔案 (.xlsx / .xlsm) 拖曳到此處，或使用下方「瀏覽...」按鈕選擇";
        }

        private void OnBrowseClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "選擇要壓縮減肥的 Excel 檔案";
                ofd.Filter = "Excel 活頁簿 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有檔案 (*.*)|*.*";
                ofd.CheckFileExists = true;
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    SetSelectedFile(ofd.FileName, "瀏覽選取");
                }
            }
        }

        private void SetSelectedFile(string filePath, string sourceMethod)
        {
            _txtFilePath.Text = filePath;
            _logger.LogInfo(string.Format("使用者透過[{0}]選取檔案：{1}", sourceMethod, filePath));

            if (File.Exists(filePath))
            {
                FileInfo fi = new FileInfo(filePath);
                AppendStatus(string.Format("[{0:HH:mm:ss}] 已載入檔案：{1}（目前大小：{2}）",
                    DateTime.Now, filePath, ExcelCompressor.FormatBytes(fi.Length)), Color.FromArgb(30, 80, 140), false);
            }
            else
            {
                AppendStatus(string.Format("[{0:HH:mm:ss}] 警告：路徑不存在 -> {1}", DateTime.Now, filePath), Color.DarkOrange, false);
            }
        }

        private async void OnExecuteClick(object sender, EventArgs e)
        {
            if (_isRunning) return;

            string inputPath = _txtFilePath.Text.Trim().Trim('"');
            if (string.IsNullOrEmpty(inputPath))
            {
                MessageBox.Show(this, "請先選擇或拖曳一個 Excel 檔案 (.xlsx / .xlsm)！", "尚未選擇檔案", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _logger.LogWarning("使用者點擊執行，但尚未選擇任何檔案。");
                return;
            }

            CompressionOptions options = new CompressionOptions
            {
                CleanEmptyRowsAndCells = _chkCleanEmpty.Checked,
                CompressImages = _chkCompressImages.Checked,
                DeleteCroppedImageAreas = _chkDeleteCroppedImages.Checked,
                ConvertOpaquePngToJpeg = _chkConvertPngToJpeg.Checked,
                TargetPpi = GetSelectedTargetPpi(),
                JpegQuality = (int)_numJpegQuality.Value,
                MaxImageDimension = (int)_numMaxImageDim.Value,
                RemoveCalcChain = _chkRemoveCalcChain.Checked,
                MinifyXml = _chkMinifyXml.Checked
            };

            SetRunningState(true);
            _progressBar.Value = 0;
            _lblProgressText.Text = "準備中...";
            UpdateSummaryBanner(Color.FromArgb(255, 248, 225), Color.FromArgb(140, 95, 10),
                "執行中...", "正在處理 Excel 檔案，請稍候（原檔不會被修改）...");

            AppendStatus(string.Format("[{0:HH:mm:ss}] 開始執行壓縮：{1}", DateTime.Now, Path.GetFileName(inputPath)),
                Color.FromArgb(24, 90, 58), true);

            Action<int, string> progressCallback = (percent, msg) =>
            {
                if (IsDisposed) return;
                BeginInvoke((Action)(() =>
                {
                    _progressBar.Value = Math.Max(0, Math.Min(100, percent));
                    _lblProgressText.Text = msg;
                }));
            };

            CompressionResult result = await Task.Run(() => _compressor.Compress(inputPath, options, progressCallback));

            SetRunningState(false);

            if (result.Success)
            {
                _lastOutputPath = result.OutputPath;
                _btnOpenOutputFolder.Enabled = true;

                string savedStr = ExcelCompressor.FormatBytes(result.SavedBytes);
                string origStr = ExcelCompressor.FormatBytes(result.OriginalBytes);
                string newStr = ExcelCompressor.FormatBytes(result.CompressedBytes);

                if (result.UsedOriginalCopyBecauseNoSmaller)
                {
                    UpdateSummaryBanner(
                        Color.FromArgb(232, 245, 238),
                        Color.FromArgb(24, 106, 62),
                        string.Format("執行成功（檔案已處於最佳壓縮狀態，另存新檔完成）"),
                        string.Format("原始大小：{0} -> 新檔大小：{1}（未再縮小，已安全另存新檔）", origStr, newStr));
                }
                else
                {
                    UpdateSummaryBanner(
                        Color.FromArgb(228, 247, 234),
                        Color.FromArgb(20, 108, 60),
                        string.Format("執行成功！成功減肥 {0}（減少 {1:F2}%）", savedStr, result.SavedPercent),
                        string.Format("原始：{0}  →  壓縮後：{1}  |  耗時：{2:F2} 秒", origStr, newStr, result.Elapsed.TotalSeconds));
                }

                AppendStatus("  ✔ 執行結果：成功", Color.FromArgb(20, 120, 60), true);
                AppendStatus(string.Format("  • 原始大小：{0} ({1:N0} bytes)", origStr, result.OriginalBytes), Color.Black, false);
                AppendStatus(string.Format("  • 壓縮後大小：{0} ({1:N0} bytes)", newStr, result.CompressedBytes), Color.Black, false);
                AppendStatus(string.Format("  • 減肥成果：減少 {0}（{1:F2}%）", savedStr, result.SavedPercent), Color.FromArgb(20, 120, 60), true);
                AppendStatus(string.Format("  • 處理明細：掃描 {0} 張工作表｜移除 {1:N0} 空白列、{2:N0} 空白儲存格｜刪除 {3} 張圖片裁剪區（省下 {4}）｜壓縮 {5} 張圖片（省下 {6}，其中 {7} 張不透明 PNG 轉為 JPEG）｜移除運算快取：{8}",
                    result.SheetsProcessed,
                    result.EmptyRowsRemoved,
                    result.EmptyCellsRemoved,
                    result.ImagesCropped,
                    ExcelCompressor.FormatBytes(result.CroppedBytesSaved),
                    result.ImagesCompressed,
                    ExcelCompressor.FormatBytes(result.ImageBytesSaved),
                    result.PngConvertedToJpeg,
                    result.CalcChainRemoved ? "是" : "否"), Color.FromArgb(70, 70, 70), false);
                AppendStatus(string.Format("  • 另存新檔：{0}", result.OutputPath), Color.FromArgb(30, 80, 140), false);
                if (result.HasVbaMacros)
                {
                    AppendStatus("  ⚠ 安全提示：此檔案為含巨集活頁簿 (.xlsm)，已原封保留 VBA 巨集，請確認檔案來源可信。", Color.DarkOrange, false);
                }
                AppendStatus(string.Format("  • 耗時：{0:F2} 秒", result.Elapsed.TotalSeconds), Color.Gray, false);
                AppendStatus("----------------------------------------------------------------", Color.Silver, false);
            }
            else
            {
                UpdateSummaryBanner(
                    Color.FromArgb(253, 235, 235),
                    Color.FromArgb(175, 35, 35),
                    "執行失敗！",
                    result.ErrorMessage);

                AppendStatus("  ✘ 執行結果：失敗", Color.FromArgb(185, 30, 30), true);
                AppendStatus("  • 失敗原因：" + result.ErrorMessage, Color.FromArgb(185, 30, 30), false);
                AppendStatus("  • 詳細錯誤已寫入 LOG：" + _logger.CurrentLogFilePath, Color.Gray, false);
                AppendStatus("----------------------------------------------------------------", Color.Silver, false);
            }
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
            _txtFilePath.Enabled = !running;
            _chkCleanEmpty.Enabled = !running;
            _chkCompressImages.Enabled = !running;
            _chkDeleteCroppedImages.Enabled = !running;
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
