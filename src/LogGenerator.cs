// 日志生成器 —— 施工日记 / 监理日志 三步工具（Windows 单文件便携版）
// 编译：csc /target:winexe /out:日志生成器.exe /win32icon:app.ico /resource:payload.zip,payload.zip /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll LogGenerator.cs
using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace LogGenerator
{
    public class MainForm : Form
    {
        // ---- 控件 ----
        TextBox tbWork;            // 工作内容 Excel
        TextBox tbData;            // 资料日期 Excel
        TextBox tbOut;             // 输出目录
        TextBox tbWeather;         // 天气文件（可选）
        TextBox tbName, tbOwner, tbBuilder, tbSupervisor;
        ComboBox cbSource;         // 天气来源
        Button btnStep1, btnStep2, btnStep3, btnOpenOut;
        TextBox logBox;
        Label lblStatus;
        string exeDir;             // exe 所在目录
        string dataRoot;           // 用户数据目录（工程信息 / 配置 / 缓存 / 输入 / 输出）
        string runtimeDir;         // 内置脚本与模板解压目录
        string logPath;            // 运行日志文件
        bool officeOk;             // 是否检测到 Word / WPS

        public MainForm()
        {
            // 高 DPI 感知（必须在窗体创建前）
            try { SetProcessDPIAware(); } catch { }

            exeDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar);
            try { PrepareEnvironment(); }
            catch (Exception ex)
            {
                MessageBox.Show("初始化失败：" + ex.Message + "\r\n\r\n可尝试把程序放到有写入权限的目录后重新运行。",
                    "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Environment.Exit(1);
                return;
            }

            officeOk = DetectOffice();
            BuildUi();
            LoadProjectInfo();
            ShowEnvInfo();
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        const int EM_SETCUEBANNER = 0x1501;

        // ================= 便携运行环境 =================
        // 脚本、模板、天气数据全部内嵌在 exe 中，启动时解压到运行目录。
        // 用户数据（工程信息、配置、缓存、工作内容、输出）单独存放，升级 exe 不会丢。
        void PrepareEnvironment()
        {
            dataRoot = ResolveDataRoot();
            runtimeDir = Path.Combine(dataRoot, "runtime");
            logPath = Path.Combine(dataRoot, "运行日志.txt");
            Directory.CreateDirectory(runtimeDir);
            ExtractPayload();

            SeedUserFile("资料日期.xlsx", true);
            SeedUserFile("资料日期模板.xlsx", false);
            SeedUserFile("项目配置.json", true);
            SeedLargerFile("天气缓存.json");
            SeedLegacyOnly("工程信息.json");

            Directory.CreateDirectory(Path.Combine(dataRoot, "工作内容"));
            Directory.CreateDirectory(Path.Combine(dataRoot, "输出"));
            Directory.CreateDirectory(Path.Combine(runtimeDir, "_临时"));
        }

        string ResolveDataRoot()
        {
            if (!CanWrite(exeDir))
            {
                var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                return Path.Combine(local, "日志生成器");
            }
            // 放在旧版工具目录里：沿用原目录，直接接管原有工程信息、台账、输出
            if (File.Exists(Path.Combine(exeDir, "工程信息.json")) ||
                File.Exists(Path.Combine(exeDir, "资料日期.xlsx")) ||
                Directory.Exists(Path.Combine(exeDir, "scripts")))
                return exeDir;
            return Path.Combine(exeDir, "运行数据");
        }

        bool CanWrite(string dir)
        {
            try
            {
                var probe = Path.Combine(dir, ".write_test_" + Guid.NewGuid().ToString("N"));
                using (var fs = File.Create(probe)) { }
                File.Delete(probe);
                return true;
            }
            catch { return false; }
        }

        void ExtractPayload()
        {
            var asm = Assembly.GetExecutingAssembly();
            using (var stream = asm.GetManifestResourceStream("payload.zip"))
            {
                if (stream == null) throw new InvalidOperationException("内置资源缺失（payload.zip），请重新下载完整程序。");
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        if (string.IsNullOrEmpty(entry.Name)) continue;
                        var dst = Path.Combine(runtimeDir, entry.FullName.Replace('/', Path.DirectorySeparatorChar));
                        var dir = Path.GetDirectoryName(dst);
                        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                        try { entry.ExtractToFile(dst, true); }
                        catch (IOException ex)
                        {
                            throw new IOException("无法写入 " + dst + "（文件可能正被占用）。请关闭已打开的日志/脚本后重试。", ex);
                        }
                    }
                }
            }
        }

        void SeedUserFile(string name, bool preferLegacy)
        {
            var dst = Path.Combine(dataRoot, name);
            if (File.Exists(dst)) return;
            var legacy = Path.Combine(exeDir, name);
            if (preferLegacy && !string.Equals(legacy, dst, StringComparison.OrdinalIgnoreCase) && File.Exists(legacy))
            {
                File.Copy(legacy, dst);
                return;
            }
            var src = Path.Combine(runtimeDir, name);
            if (File.Exists(src)) File.Copy(src, dst);
        }

        // 缓存只补不降级：内置缓存更完整时替换旧的，用户缓存更大时保留
        void SeedLargerFile(string name)
        {
            var dst = Path.Combine(dataRoot, name);
            var src = Path.Combine(runtimeDir, name);
            if (!File.Exists(src)) return;
            if (!File.Exists(dst) || new FileInfo(dst).Length < new FileInfo(src).Length)
                File.Copy(src, dst, true);
        }

        void SeedLegacyOnly(string name)
        {
            var dst = Path.Combine(dataRoot, name);
            var legacy = Path.Combine(exeDir, name);
            if (!File.Exists(dst) && !string.Equals(legacy, dst, StringComparison.OrdinalIgnoreCase) && File.Exists(legacy))
                File.Copy(legacy, dst);
        }

        bool DetectOffice()
        {
            try { return Type.GetTypeFromProgID("Word.Application") != null; }
            catch { return false; }
        }

        void ShowEnvInfo()
        {
            LogClear();
            LogLine("数据目录：" + dataRoot);
            LogLine("运行日志：" + logPath);
            if (officeOk)
            {
                Status("就绪（已检测到 Word/WPS）");
            }
            else
            {
                Status("就绪（未检测到 Word/WPS，第二步需要）");
                LogLine("提示：未检测到 Microsoft Word 或 WPS Office。第一步可直接使用；");
                LogLine("      第二、三步要生成/核对 .doc 日志，需要本机安装其中之一。");
            }
        }

        // ================= UI =================
        void BuildUi()
        {
            this.Text = "施工日记 / 监理日志 生成工具（便携版）";
            this.Font = new Font("Microsoft YaHei UI", 9F);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.MinimumSize = new Size(780, 740);
            this.Size = new Size(880, 900);
            this.BackColor = Color.FromArgb(245, 247, 251);
            this.AllowDrop = true;
            this.DragEnter += Form_DragEnter;
            this.DragDrop += Form_DragDrop;

            // ---------- 顶部标题 ----------
            var top = new Panel { Dock = DockStyle.Top, Height = 68, BackColor = Color.FromArgb(28, 100, 242) };
            top.Paint += (s, e) =>
            {
                using (var brush = new System.Drawing.Drawing2D.LinearGradientBrush(top.ClientRectangle,
                    Color.FromArgb(37, 99, 235), Color.FromArgb(14, 165, 233), 0F))
                {
                    e.Graphics.FillRectangle(brush, top.ClientRectangle);
                }
            };
            var title = new Label
            {
                Text = "施工日记 · 监理日志 生成工具",
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 13F, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(18, 10)
            };
            var sub = new Label
            {
                Text = "单文件运行，脚本与模板已内置；文件可直接拖入输入框，拖到空白处按类型自动分配",
                ForeColor = Color.FromArgb(219, 234, 254),
                Font = new Font("Microsoft YaHei UI", 9F),
                AutoSize = true,
                Location = new Point(20, 39)
            };
            top.Controls.Add(title);
            top.Controls.Add(sub);

            // ---------- 主体：单列铺满，卡片随窗口宽度伸缩 ----------
            var body = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(245, 247, 251),
                Padding = new Padding(12, 10, 12, 12),
                ColumnCount = 1,
                RowCount = 5,
                AutoScroll = true
            };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 154F));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 198F));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 122F));
            body.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // ---- 文件选择 ----
            var gFile = NewGroup("文件选择");
            var tFile = NewCardGrid(3, 3);
            tFile.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
            tFile.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tFile.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84F));
            for (int i = 0; i < 3; i++) tFile.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            TextBox tbDataT, tbWorkT, tbWxT;
            AddFileRow(tFile, 0, "资料日期台账", "拖入或选择工程报验节点台账（.xlsx），第一步输入",
                out tbDataT, new string[] { ".xlsx", ".xlsm" });
            AddFileRow(tFile, 1, "工作内容核对表", "拖入或选择第一步生成、核对后的 Excel（第二步输入）",
                out tbWorkT, new string[] { ".xlsx", ".xlsm" });
            AddFileRow(tFile, 2, "天气文件", "可选：拖入天气 Excel / JSON；留空则用程序自带缓存",
                out tbWxT, new string[] { ".xlsx", ".xlsm", ".json", ".csv" });
            tbData = tbDataT; tbWork = tbWorkT; tbWeather = tbWxT;
            gFile.Controls.Add(tFile);
            body.Controls.Add(gFile, 0, 0);

            // ---- 工程信息 ----
            var gInfo = NewGroup("工程信息（写入封面）");
            var tInfo = NewCardGrid(2, 4);
            tInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
            tInfo.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            for (int i = 0; i < 4; i++) tInfo.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            AddTextRow(tInfo, 0, "工程名称", out tbName);
            AddTextRow(tInfo, 1, "建设单位", out tbOwner);
            AddTextRow(tInfo, 2, "施工单位", out tbBuilder);
            AddTextRow(tInfo, 3, "监理单位", out tbSupervisor);
            gInfo.Controls.Add(tInfo);
            body.Controls.Add(gInfo, 0, 1);

            // ---- 输出 ----
            var gOut = NewGroup("输出");
            var tOut = NewCardGrid(3, 2);
            tOut.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
            tOut.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tOut.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84F));
            for (int i = 0; i < 2; i++) tOut.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));

            var labOut = NewGridLabel("输出目录");
            tbOut = NewGridTextBox();
            tbOut.Text = Path.Combine(dataRoot, "输出");
            EnableFolderDrop(tbOut);
            var btnOut = NewSmallButton("浏览…");
            btnOut.Dock = DockStyle.Fill;
            btnOut.Margin = new Padding(0, 2, 0, 2);
            btnOut.Click += (s, e) => PickFolder(tbOut);
            tOut.Controls.Add(labOut, 0, 0);
            tOut.Controls.Add(tbOut, 1, 0);
            tOut.Controls.Add(btnOut, 2, 0);

            var labSrc = NewGridLabel("天气来源");
            cbSource = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Anchor = AnchorStyles.Left,
                Width = 200,
                Font = new Font("Microsoft YaHei UI", 9F),
                Margin = new Padding(0, 3, 8, 0)
            };
            cbSource.Items.AddRange(new object[] { "智能（缓存优先，缺的联网）", "仅缓存（不联网）", "仅本地文件", "仅在线抓取", "工作内容回填（读Excel天气列）" });
            cbSource.SelectedIndex = 0;
            tOut.Controls.Add(labSrc, 0, 1);
            tOut.Controls.Add(cbSource, 1, 1);
            gOut.Controls.Add(tOut);
            body.Controls.Add(gOut, 0, 2);

            // ---- 操作按钮 ----
            var flow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 10)
            };
            for (int i = 0; i < 4; i++) flow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            flow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            btnStep1 = NewBigButton("第一步 生成工作内容", Color.FromArgb(28, 100, 242));
            btnStep2 = NewBigButton("第二步 生成两份日志", Color.FromArgb(13, 148, 106));
            btnStep3 = NewBigButton("第三步 核对日志", Color.FromArgb(217, 119, 6));
            btnOpenOut = NewBigButton("打开输出目录", Color.FromArgb(107, 114, 128));
            btnStep1.Click += (s, e) => RunStep("1");
            btnStep2.Click += (s, e) => RunStep("2");
            btnStep3.Click += (s, e) => RunStep("3");
            btnOpenOut.Click += (s, e) => OpenOutput();
            var btns = new Button[] { btnStep1, btnStep2, btnStep3, btnOpenOut };
            for (int i = 0; i < btns.Length; i++)
            {
                btns[i].Dock = DockStyle.Fill;
                btns[i].Margin = new Padding(0, 0, i == btns.Length - 1 ? 0 : 8, 0);
                flow.Controls.Add(btns[i], i, 0);
            }
            body.Controls.Add(flow, 0, 3);

            // ---- 运行日志 ----
            var gLog = NewGroup("运行日志");
            var tLog = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(16, 0, 16, 0),
                BackColor = Color.White
            };
            tLog.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            tLog.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            tLog.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
            logBox = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Dock = DockStyle.Fill,
                Margin = new Padding(0),
                Font = new Font("Consolas", 8.5F),
                BackColor = Color.FromArgb(248, 250, 252),
                BorderStyle = BorderStyle.FixedSingle
            };
            logBox.Text = "等待执行任务…";
            lblStatus = new Label
            {
                Text = "就绪",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Margin = new Padding(0, 3, 0, 0),
                ForeColor = Color.FromArgb(100, 116, 139)
            };
            tLog.Controls.Add(logBox, 0, 0);
            tLog.Controls.Add(lblStatus, 0, 1);
            gLog.Controls.Add(tLog);
            body.Controls.Add(gLog, 0, 4);

            this.Controls.Add(body);
            this.Controls.Add(top);
            EnableBackgroundDrop(body);
            EnableBackgroundDrop(top);
        }

        TableLayoutPanel NewCardGrid(int cols, int rows)
        {
            return new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = cols,
                RowCount = rows,
                Padding = new Padding(16, 0, 16, 0),
                Margin = new Padding(0),
                BackColor = Color.White
            };
        }

        Label NewGridLabel(string text)
        {
            return new Label
            {
                Text = text,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoSize = false,
                Margin = new Padding(0, 0, 8, 0),
                Font = new Font("Microsoft YaHei UI", 9F),
                ForeColor = Color.FromArgb(71, 85, 105)
            };
        }

        TextBox NewGridTextBox()
        {
            return new TextBox
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 4, 8, 4),
                Font = new Font("Microsoft YaHei UI", 9F),
                BorderStyle = BorderStyle.FixedSingle
            };
        }

        void EnableBackgroundDrop(Control c)
        {
            if (c is TextBox || c is Button || c is ComboBox || c is ScrollBar) return;
            c.AllowDrop = true;
            c.DragEnter += Form_DragEnter;
            c.DragDrop += Form_DragDrop;
            foreach (Control child in c.Controls) EnableBackgroundDrop(child);
        }

        FlatGroupBox NewGroup(string title)
        {
            return new FlatGroupBox
            {
                Text = title,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 10),
                Padding = new Padding(0, 36, 0, 8),
                Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(51, 65, 85)
            };
        }

        void AddFileRow(TableLayoutPanel g, int row, string label, string cue, out TextBox tb, string[] exts)
        {
            var lab = NewGridLabel(label);
            tb = NewGridTextBox();
            var box = tb;
            EnableFileDrop(box, exts);
            SetCue(box, cue);
            var tipTip = new ToolTip();
            tipTip.SetToolTip(box, cue + "；也可以点击右侧「选择…」或拖到窗口空白处");
            var btn = NewSmallButton("选择…");
            btn.Dock = DockStyle.Fill;
            btn.Margin = new Padding(0, 2, 0, 2);
            btn.Click += (s, e) => PickExcel(box);
            g.Controls.Add(lab, 0, row);
            g.Controls.Add(tb, 1, row);
            g.Controls.Add(btn, 2, row);
        }

        void SetCue(TextBox tb, string text)
        {
            tb.HandleCreated += (s, e) => SendMessage(tb.Handle, EM_SETCUEBANNER, (IntPtr)1, text);
        }

        bool MatchExt(string path, string[] exts)
        {
            if (string.IsNullOrEmpty(path) || exts == null) return false;
            var ext = Path.GetExtension(path).ToLowerInvariant();
            foreach (var x in exts) { if (ext == x) return true; }
            return false;
        }

        void EnableFileDrop(TextBox tb, string[] exts)
        {
            tb.AllowDrop = true;
            tb.DragEnter += (s, e) =>
            {
                e.Effect = DragDropEffects.None;
                if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files == null || files.Length == 0) return;
                if (Directory.Exists(files[0]) || MatchExt(files[0], exts))
                {
                    e.Effect = DragDropEffects.Copy;
                    tb.BackColor = Color.FromArgb(239, 246, 255);
                }
            };
            tb.DragOver += (s, e) =>
            {
                if (!e.Data.GetDataPresent(DataFormats.FileDrop)) { e.Effect = DragDropEffects.None; return; }
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0 && (Directory.Exists(files[0]) || MatchExt(files[0], exts)))
                    e.Effect = DragDropEffects.Copy;
                else
                    e.Effect = DragDropEffects.None;
            };
            tb.DragLeave += (s, e) => { tb.BackColor = Color.White; };
            tb.DragDrop += (s, e) =>
            {
                tb.BackColor = Color.White;
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files == null || files.Length == 0) return;
                var f = files[0];
                if (Directory.Exists(f) || MatchExt(f, exts))
                {
                    tb.Text = f;
                    tb.SelectionStart = tb.TextLength;
                    LogLine("已拖入文件：" + f);
                }
            };
        }

        void EnableFolderDrop(TextBox tb)
        {
            tb.AllowDrop = true;
            tb.DragEnter += (s, e) =>
            {
                e.Effect = DragDropEffects.None;
                if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0 && Directory.Exists(files[0]))
                {
                    e.Effect = DragDropEffects.Copy;
                    tb.BackColor = Color.FromArgb(239, 246, 255);
                }
            };
            tb.DragOver += (s, e) =>
            {
                var files = e.Data.GetDataPresent(DataFormats.FileDrop) ? e.Data.GetData(DataFormats.FileDrop) as string[] : null;
                e.Effect = (files != null && files.Length > 0 && Directory.Exists(files[0])) ? DragDropEffects.Copy : DragDropEffects.None;
            };
            tb.DragLeave += (s, e) => { tb.BackColor = Color.White; };
            tb.DragDrop += (s, e) =>
            {
                tb.BackColor = Color.White;
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files == null || files.Length == 0) return;
                if (Directory.Exists(files[0]))
                {
                    tb.Text = files[0];
                    tb.SelectionStart = tb.TextLength;
                    LogLine("已拖入输出目录：" + files[0]);
                }
            };
        }

        void Form_DragEnter(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        void Form_DragDrop(object sender, DragEventArgs e)
        {
            var files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files == null || files.Length == 0) return;
            var f = files[0];
            TextBox target = null;
            if (Directory.Exists(f)) target = tbOut;
            else if (MatchExt(f, new string[] { ".json", ".csv" })) target = tbWeather;
            else if (MatchExt(f, new string[] { ".xlsx", ".xlsm" }))
            {
                var name = Path.GetFileNameWithoutExtension(f);
                if (name.Contains("天气") || name.Contains("历史")) target = tbWeather;
                else if (name.Contains("工作内容") || name.Contains("核对")) target = tbWork;
                else target = tbData;
            }
            if (target == null) return;
            target.Text = f;
            target.SelectionStart = target.TextLength;
            LogLine("已拖入文件：" + f);
        }

        void AddTextRow(TableLayoutPanel g, int row, string label, out TextBox tb)
        {
            var lab = NewGridLabel(label);
            tb = NewGridTextBox();
            g.Controls.Add(lab, 0, row);
            g.Controls.Add(tb, 1, row);
        }

        Button NewSmallButton(string text)
        {
            var b = new Button
            {
                Text = text,
                Size = new Size(78, 27),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(248, 250, 252),
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Microsoft YaHei UI", 8.5F),
                Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            b.FlatAppearance.BorderSize = 1;
            b.MouseEnter += (s, e) =>
            {
                b.BackColor = Color.FromArgb(239, 246, 255);
                b.ForeColor = Color.FromArgb(29, 78, 216);
            };
            b.MouseLeave += (s, e) =>
            {
                b.BackColor = Color.FromArgb(248, 250, 252);
                b.ForeColor = Color.FromArgb(51, 65, 85);
            };
            return b;
        }

        Button NewBigButton(string text, Color color)
        {
            var b = new Button
            {
                Text = text,
                Size = new Size(180, 40),
                FlatStyle = FlatStyle.Flat,
                BackColor = color,
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold),
                Margin = new Padding(0, 0, 10, 0),
                Cursor = Cursors.Hand
            };
            b.FlatAppearance.BorderSize = 0;
            var baseColor = color;
            b.MouseEnter += (s, e) => { if (b.Enabled) b.BackColor = ControlPaint.Light(baseColor, 0.12f); };
            b.MouseLeave += (s, e) => { b.BackColor = baseColor; };
            return b;
        }

        void PickExcel(TextBox tb)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Filter = "Excel 文件 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有文件 (*.*)|*.*";
                dlg.Title = "选择文件";
                if (File.Exists(tb.Text)) dlg.InitialDirectory = Path.GetDirectoryName(tb.Text);
                if (dlg.ShowDialog() == DialogResult.OK) tb.Text = dlg.FileName;
            }
        }

        void PickFolder(TextBox tb)
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择输出目录";
                if (Directory.Exists(tb.Text)) dlg.SelectedPath = tb.Text;
                if (dlg.ShowDialog() == DialogResult.OK) tb.Text = dlg.SelectedPath;
            }
        }

        // ================= 配置读写 =================
        string InfoJsonPath { get { return Path.Combine(dataRoot, "工程信息.json"); } }

        void LoadProjectInfo()
        {
            try
            {
                if (File.Exists(InfoJsonPath))
                {
                    var json = File.ReadAllText(InfoJsonPath, Encoding.UTF8);
                    tbName.Text = GetJsonStr(json, "工程名称");
                    tbOwner.Text = GetJsonStr(json, "建设单位");
                    tbBuilder.Text = GetJsonStr(json, "施工单位");
                    tbSupervisor.Text = GetJsonStr(json, "监理单位");
                }
            }
            catch { }
            // 默认路径独立于工程信息，工程信息缺失/损坏时也能直接运行第一步
            var defWork = Path.Combine(dataRoot, "工作内容", "工作内容_待核对.xlsx");
            if (File.Exists(defWork)) tbWork.Text = defWork;
            var defData = Path.Combine(dataRoot, "资料日期.xlsx");
            if (File.Exists(defData)) tbData.Text = defData;
        }

        string GetJsonStr(string json, string key)
        {
            var m = System.Text.RegularExpressions.Regex.Match(json,
                "\"" + key + "\"\\s*:\\s*\"([^\"]*)\"");
            return m.Success ? m.Groups[1].Value : "";
        }

        void SaveProjectInfo()
        {
            var sb = new StringBuilder();
            sb.AppendLine("{");
            sb.AppendLine("    \"工程名称\":  \"" + Esc(tbName.Text) + "\",");
            sb.AppendLine("    \"建设单位\":  \"" + Esc(tbOwner.Text) + "\",");
            sb.AppendLine("    \"施工单位\":  \"" + Esc(tbBuilder.Text) + "\",");
            sb.AppendLine("    \"监理单位\":  \"" + Esc(tbSupervisor.Text) + "\"");
            sb.Append("}");
            File.WriteAllText(InfoJsonPath, sb.ToString(), new UTF8Encoding(false));
        }

        string Esc(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"");
        }

        // ================= 执行 =================
        string SourceArg()
        {
            switch (cbSource.SelectedIndex)
            {
                case 0: return "智能";
                case 1: return "缓存";
                case 2: return "本地";
                case 3: return "在线";
                case 4: return "回填";
                default: return "智能";
            }
        }

        string ScriptPath(string name) { return Path.Combine(runtimeDir, "scripts", name); }

        void RunStep(string step)
        {
            if ((step == "2" || step == "3") && !DetectOffice())
            {
                LogLine("[提示] 未检测到 Word/WPS，已停止第二步/第三步。");
                MessageBox.Show("生成和核对 .doc 日志需要本机安装 Microsoft Word 或 WPS Office。\r\n\r\n" +
                    "第一步（生成工作内容）不需要 Office，可以正常使用。",
                    "未检测到 Word / WPS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (step == "1" && !RequireFile(tbData.Text, "请先选择《资料日期》台账文件")) return;
            if (step == "2")
            {
                if (!RequireFile(tbWork.Text, "请先选择核对后的《工作内容》Excel")) return;
                if (string.IsNullOrWhiteSpace(tbName.Text) || string.IsNullOrWhiteSpace(tbBuilder.Text))
                {
                    LogLine("[提示] 缺少工程名称或施工单位。");
                    MessageBox.Show("请填写「工程名称」和「施工单位」（封面要用）。", "提示",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            if (step == "2" || step == "3")
            {
                if (string.IsNullOrWhiteSpace(tbOut.Text) || !Directory.Exists(tbOut.Text))
                {
                    LogLine("[提示] 输出目录不存在：" + tbOut.Text);
                    MessageBox.Show("输出目录不存在，请重新选择。", "提示",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            SaveProjectInfo();
            SetBusy(true);
            LogClear();
            LogLine("[" + DateTime.Now.ToString("HH:mm:ss") + "] 开始执行…");

            try
            {
                string args = BuildArgs(step);
                string script = step == "1" ? "工作内容.ps1" : (step == "2" ? "第二步_生成日志.ps1" : "第三步_核对日志.ps1");
                var psi = new ProcessStartInfo
                {
                    FileName = "powershell.exe",
                    Arguments = "-NoProfile -ExecutionPolicy Bypass -File \"" + ScriptPath(script) + "\"" + args,
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    CreateNoWindow = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                    WorkingDirectory = runtimeDir
                };
                LogLine("> powershell -File scripts\\" + script + args);
                LogLine("");

                var p = Process.Start(psi);
                p.OutputDataReceived += (s, e) => { if (e.Data != null) this.BeginInvoke((Action)(() => LogLine(e.Data))); };
                p.ErrorDataReceived += (s, e) => { if (e.Data != null) this.BeginInvoke((Action)(() => LogLine(e.Data))); };
                p.BeginOutputReadLine();
                p.BeginErrorReadLine();
                p.EnableRaisingEvents = true;
                p.Exited += (s, e) =>
                {
                    this.BeginInvoke((Action)(() =>
                    {
                        LogLine("");
                        LogLine(p.ExitCode == 0 ? "[完成] 执行成功。" : "[异常] 退出码 " + p.ExitCode + "，请查看上方日志。");
                        if (p.ExitCode == 0 && step == "1")
                        {
                            var wp = DefaultWorkPath();
                            if (File.Exists(wp))
                            {
                                tbWork.Text = wp;
                                LogLine("[提示] 已自动选择生成的工作内容，核对保存后可直接做第二步。");
                            }
                        }
                        SetBusy(false);
                        Status(p.ExitCode == 0 ? "完成" : "出错");
                    }));
                };
            }
            catch (Exception ex)
            {
                LogLine("[错误] " + ex.Message);
                SetBusy(false);
            }
        }

        string BuildArgs(string step)
        {
            var sb = new StringBuilder();
            string cfgPath = Path.Combine(dataRoot, "项目配置.json");
            if (step == "1")
            {
                sb.Append(" -资料文件 \"" + tbData.Text + "\"");
                sb.Append(" -输出 \"" + DefaultWorkPath() + "\"");
                sb.Append(" -配置 \"" + cfgPath + "\"");
                sb.Append(" -天气来源 " + SourceArg());
                var cachePath1 = Path.Combine(dataRoot, "天气缓存.json");
                var histPath1 = Path.Combine(runtimeDir, "历史天气提取.xlsx");
                if (!string.IsNullOrWhiteSpace(tbWeather.Text))
                {
                    var ext = Path.GetExtension(tbWeather.Text).ToLower();
                    if (ext == ".json") cachePath1 = tbWeather.Text;
                    else if (ext == ".xlsx" || ext == ".xlsm") histPath1 = tbWeather.Text;
                }
                sb.Append(" -缓存文件 \"" + cachePath1 + "\"");
                sb.Append(" -历史文件 \"" + histPath1 + "\"");
            }
            else if (step == "2")
            {
                sb.Append(" -工作内容文件 \"" + tbWork.Text + "\"");
                sb.Append(" -工程名称 \"" + tbName.Text + "\"");
                sb.Append(" -建设单位 \"" + tbOwner.Text + "\"");
                sb.Append(" -施工单位 \"" + tbBuilder.Text + "\"");
                if (!string.IsNullOrWhiteSpace(tbSupervisor.Text))
                    sb.Append(" -监理单位 \"" + tbSupervisor.Text + "\"");
                sb.Append(" -天气来源 " + SourceArg());
                sb.Append(" -输出目录 \"" + tbOut.Text + "\"");
                sb.Append(" -配置 \"" + cfgPath + "\"");

                var cachePath = Path.Combine(dataRoot, "天气缓存.json");
                var histPath = Path.Combine(runtimeDir, "历史天气提取.xlsx");
                if (!string.IsNullOrWhiteSpace(tbWeather.Text))
                {
                    var ext = Path.GetExtension(tbWeather.Text).ToLower();
                    if (ext == ".json") cachePath = tbWeather.Text;
                    else if (ext == ".xlsx" || ext == ".xlsm") histPath = tbWeather.Text;
                }
                sb.Append(" -缓存文件 \"" + cachePath + "\"");
                sb.Append(" -历史文件 \"" + histPath + "\"");
            }
            else
            {
                sb.Append(" -工作内容文件 \"" + tbWork.Text + "\"");
                sb.Append(" -输出报告 \"" + Path.Combine(tbOut.Text, "核对报告.txt") + "\"");
                sb.Append(" -报告目录 \"" + tbOut.Text + "\"");
                sb.Append(" -配置 \"" + cfgPath + "\"");
            }
            return sb.ToString();
        }

        string DefaultWorkPath()
        {
            var dir = Path.Combine(dataRoot, "工作内容");
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return Path.Combine(dir, "工作内容_待核对.xlsx");
        }

        bool RequireFile(string path, string msg)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                LogLine("[提示] " + msg);
                MessageBox.Show(msg, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            return true;
        }

        void OpenOutput()
        {
            var dir = string.IsNullOrWhiteSpace(tbOut.Text) ? Path.Combine(dataRoot, "输出") : tbOut.Text;
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            Process.Start("explorer.exe", dir);
        }

        void SetBusy(bool busy)
        {
            btnStep1.Enabled = !busy;
            btnStep2.Enabled = !busy;
            btnStep3.Enabled = !busy;
            btnOpenOut.Enabled = !busy;
            this.UseWaitCursor = busy;
        }

        void Status(string s) { lblStatus.Text = s; }

        void LogClear()
        {
            if (logBox.InvokeRequired) { logBox.BeginInvoke((Action)(() => LogClear())); return; }
            logBox.Clear();
            try
            {
                File.WriteAllText(logPath,
                    "[" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "] 程序启动" + Environment.NewLine,
                    new UTF8Encoding(false));
            }
            catch { }
        }

        void LogLine(string s)
        {
            if (logBox.InvokeRequired) { logBox.BeginInvoke((Action)(() => LogLine(s))); return; }
            logBox.AppendText(s + Environment.NewLine);
            try { File.AppendAllText(logPath, s + Environment.NewLine, new UTF8Encoding(false)); } catch { }
        }

        [STAThread]
        static void Main()
        {
            bool created = false;
            using (var mutex = new Mutex(true, "LogGenerator_SingleInstance_v1", out created))
            {
                if (!created)
                {
                    MessageBox.Show("程序已在运行，请勿重复启动。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new MainForm());
                GC.KeepAlive(mutex);
            }
        }
    }

    // 扁平卡片式分组框，替代系统自带的分组边框，统一留白与标题样式
    public class FlatGroupBox : GroupBox
    {
        public FlatGroupBox()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
        }

        // 不使用系统分组框的标题区，标题由 OnPaint 自绘，子控件从 Padding 位置开始铺满
        public override Rectangle DisplayRectangle
        {
            get
            {
                var r = ClientRectangle;
                var p = Padding;
                return new Rectangle(r.X + p.Left, r.Y + p.Top,
                    Math.Max(0, r.Width - p.Horizontal), Math.Max(0, r.Height - p.Vertical));
            }
        }

        static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            int d = radius * 2;
            var p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var bgColor = Parent != null ? Parent.BackColor : Color.FromArgb(245, 247, 251);
            using (var bg = new SolidBrush(bgColor)) e.Graphics.FillRectangle(bg, ClientRectangle);

            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = RoundRect(rect, 8))
            {
                using (var fill = new SolidBrush(Color.White)) e.Graphics.FillPath(fill, path);
                using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1F)) e.Graphics.DrawPath(pen, path);
            }
            using (var accent = new SolidBrush(Color.FromArgb(37, 99, 235)))
                e.Graphics.FillRectangle(accent, 16, 15, 3, 13);
            using (var font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold))
                TextRenderer.DrawText(e.Graphics, Text, font, new Point(26, 11), Color.FromArgb(15, 23, 42));
        }
    }
}
