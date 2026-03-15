using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;

using CsvHelper;
using CsvHelper.Configuration;

using MailKit.Net.Smtp;
using MailKit.Security;

using MimeKit;

using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;

namespace PdfSplitterGui
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            ApplicationConfiguration.Initialize();

            // 文字コード（CP932等）を扱えるように
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

            const string WorkDir = @"C:\答案返却";
            try
            {
                Directory.CreateDirectory(WorkDir); // 無ければ作成、あれば何もしない
            }
            catch (Exception ex)
            {
                MessageBox.Show($"「答案返却」フォルダを作成できませんでした。\n{ex.Message}",
                    "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // ★起動時に students.csv を無ければ自動作成（ヘッダ1行）
            try
            {
                StudentCsv.EnsureExists(Path.Combine(WorkDir, StudentCsv.DefaultFileName));
            }
            catch (Exception ex)
            {
                MessageBox.Show($"students.csv の自動作成に失敗しました。\n{ex.Message}",
                    "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }

            // 起動直後に案内ポップアップ（必要なら文言調整）
            MessageBox.Show(
                $"{WorkDir} に、分割したいPDFファイルを格納してください。\n" +
                $"また、{WorkDir} のCSVファイルに生徒情報を入力してください。",
                "答案返却",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            );

            Application.Run(new MainForm());
        }
    }

    public class MainForm : Form
    {
        private readonly Button splitButton = new();
        private readonly Button clearButton = new();
        private readonly Button sendMailButton = new();
        private readonly Label statusLabel = new();
        private readonly Label mailStatusLabel = new();
        private readonly Label copyrightLabel = new();

        // PDF分割モード（1枚ずつ / 2枚ずつ）
        private readonly RadioButton split1Radio = new();
        private readonly RadioButton split2Radio = new();

        private const string WorkDir = @"C:\答案返却";

        
        private const string MailReadyText = WorkDir + " のCSVに従ってメール送信します";
public MainForm()
        {
            Text = "答案返却";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;

            // DPI/フォント差に強くする
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = System.Drawing.SystemFonts.MessageBoxFont;

            // 中身に合わせてフォームの高さを自動で詰める
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            const string StatusReady = @$"{WorkDir} のPDFを処理します";
            const string CopyrightText = "答案返却 Ver.2.4.1　Copyright © 2026 Soichi Furukawa All Rights Reserved.";
            const int ButtonHeight = 48;
            int paddingLR = 10 + 10;

            // いちばん長い「1行表示したいテキスト」に合わせて幅を決める（DPI/フォント差対策）
            int fixedClientWidth = new[]
            {
                560,
                TextRenderer.MeasureText(StatusReady, Font).Width + paddingLR + 80,
                TextRenderer.MeasureText(CopyrightText, Font).Width + paddingLR + 40,
            }.Max();

            MinimumSize = new System.Drawing.Size(fixedClientWidth, 0);
            MaximumSize = new System.Drawing.Size(fixedClientWidth, int.MaxValue);
            ClientSize = new System.Drawing.Size(fixedClientWidth, ClientSize.Height);

            var layout = new TableLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 6, 10, 12),
                ColumnCount = 3,
                RowCount = 7, // 分割モード / PDF分割 / クリア / PDF状態 / メール送信 / メール状態 / 著作権表示
            };

            layout.ColumnStyles.Clear();
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 15F)); // 左余白
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 70F)); // ボタン列
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 15F)); // 右余白

            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // 分割モード（ラジオボタン：横並び）
            split1Radio.Text = "1枚ずつ";
            split1Radio.AutoSize = true;
            split1Radio.Checked = true;
            split1Radio.Margin = new Padding(0, 6, 18, 0);

            split2Radio.Text = "2枚ずつ";
            split2Radio.AutoSize = true;
            split2Radio.Margin = new Padding(0, 6, 0, 0);

            var splitModePanel = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = new Padding(0, 0, 0, 2),
                Anchor = AnchorStyles.None,
            };
            splitModePanel.Controls.Add(split1Radio);
            splitModePanel.Controls.Add(split2Radio);

            // 実行するボタン
            splitButton.Text = "PDF分割";
            splitButton.AutoSize = false;
            splitButton.Dock = DockStyle.Fill;
            splitButton.Height = ButtonHeight;
            splitButton.MinimumSize = new System.Drawing.Size(0, ButtonHeight);
            splitButton.Margin = new Padding(0, 8, 0, 12);
            splitButton.Click += SplitButton_Click;

            // クリアボタン（PDF分割の下）
            clearButton.Text = "クリア";
            clearButton.AutoSize = false;
            clearButton.Dock = DockStyle.Fill;
            clearButton.Height = ButtonHeight;
            clearButton.MinimumSize = new System.Drawing.Size(0, ButtonHeight);
            clearButton.Margin = new Padding(0, 0, 0, 12);
            clearButton.Click += ClearButton_Click;

            // 説明ラベル
            statusLabel.AutoSize = true;
            statusLabel.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            statusLabel.Dock = DockStyle.Top;
            statusLabel.Margin = new Padding(0, 2, 0, 10);
            statusLabel.MaximumSize = new System.Drawing.Size(fixedClientWidth - paddingLR, 0);
            statusLabel.Text = StatusReady;

            // メール送信ボタン（★起動直後から押せる）
            sendMailButton.Text = "メール送信";
            sendMailButton.AutoSize = false;
            sendMailButton.Dock = DockStyle.Fill;
            sendMailButton.Height = ButtonHeight;
            sendMailButton.MinimumSize = new System.Drawing.Size(0, ButtonHeight);
            sendMailButton.Margin = new Padding(0, 0, 0, 12);
            sendMailButton.Enabled = true;
            sendMailButton.Click += SendMailButton_Click;

            // メール送信ボタン下の表示
            mailStatusLabel.AutoSize = true;
            mailStatusLabel.Dock = DockStyle.Fill;
            mailStatusLabel.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            mailStatusLabel.Margin = new Padding(0, 0, 0, 0);
            mailStatusLabel.Text = MailReadyText;

// 著作権表示（画面最下部）
copyrightLabel.AutoSize = true;
copyrightLabel.Dock = DockStyle.Fill;
copyrightLabel.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
copyrightLabel.Margin = new Padding(0, 10, 0, 0);
copyrightLabel.ForeColor = System.Drawing.SystemColors.GrayText;
copyrightLabel.Text = CopyrightText;

            layout.Controls.Add(splitModePanel, 0, 0);
            layout.SetColumnSpan(splitModePanel, 3);

            layout.Controls.Add(splitButton, 1, 1);
            layout.Controls.Add(clearButton, 1, 2);
            layout.Controls.Add(statusLabel, 0, 3);
            layout.SetColumnSpan(statusLabel, 3);
            layout.Controls.Add(sendMailButton, 1, 4);
            layout.Controls.Add(mailStatusLabel, 0, 5);
            layout.SetColumnSpan(mailStatusLabel, 3);
            layout.Controls.Add(copyrightLabel, 0, 6);
            layout.SetColumnSpan(copyrightLabel, 3);

            Controls.Add(layout);
        }

        private async void SplitButton_Click(object? sender, EventArgs e)
        {
            splitButton.Enabled = false;
            bool mailWasEnabled = sendMailButton.Enabled;
            sendMailButton.Enabled = false; // 分割中だけ無効
            bool enableMailAfter = mailWasEnabled;

            string statusReady = $"{WorkDir} のPDFを処理します";

            try
            {
                if (!Directory.Exists(WorkDir))
                {
                    Directory.CreateDirectory(WorkDir);
                    MessageBox.Show(
                        this,
                        "「答案返却」フォルダがないので自動作成しました。PDFファイルを格納してください。",
                        "答案返却",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    statusLabel.Text = statusReady;
                    return;
                }

                if (!PdfSplitter.HasSplittablePdf(WorkDir))
                {
                    MessageBox.Show(
                        this,
                        $"分割するPDFファイルを{WorkDir} に格納してください。",
                        "答案返却",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    statusLabel.Text = statusReady;
                    return;
                }

                int pagesPerPart = split2Radio.Checked ? 2 : 1;

                statusLabel.Text = "処理中…";
                await Task.Run(() => PdfSplitter.SplitAll(WorkDir, pagesPerPart));

                statusLabel.Text = "完了";
                enableMailAfter = true;

                MessageBox.Show(this, "終了しました。", "答案返却",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                statusLabel.Text = "エラー";
                mailStatusLabel.Text = MailReadyText;
                MessageBox.Show(this, ex.Message, "エラー",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                splitButton.Enabled = true;
                sendMailButton.Enabled = enableMailAfter;
            }
        }

        private void ClearButton_Click(object? sender, EventArgs e)
        {
            // 「答案返却」フォルダ内のPDFを全削除し、students.csv をヘッダ1行のみ残してクリアします（ログは残す）
            if (!Directory.Exists(WorkDir))
            {
                MessageBox.Show(this, $"「答案返却」フォルダ（{WorkDir}）が見つかりません。", "答案返却",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var confirm = MessageBox.Show(
                this,
                $"{WorkDir} 内のすべてのPDFファイルを削除し、students.csv を初期化します。\nよろしいですか？",
                "答案返却",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning
            );
            if (confirm != DialogResult.Yes) return;

            splitButton.Enabled = false;
            sendMailButton.Enabled = false;

            string statusReady = $"{WorkDir} のPDFを処理します";

            try
            {
                // PDF削除
                int deleted = 0;
                var errors = new List<string>();
                foreach (var pdf in Directory.GetFiles(WorkDir, "*.pdf", SearchOption.TopDirectoryOnly))
                {
                    try
                    {
                        File.Delete(pdf);
                        deleted++;
                    }
                    catch (Exception ex)
                    {
                        errors.Add($"{Path.GetFileName(pdf)}: {ex.Message}");
                    }
                }

                // students.csv をヘッダ1行のみ残す
                string csvPath = Path.Combine(WorkDir, StudentCsv.DefaultFileName);

                // 無ければ作成（ヘッダは内部仕様に合わせる）
                StudentCsv.EnsureExists(csvPath);

                // ヘッダ固定（ASCIIなので文字コード差の影響を受けにくい）
                const string header = "Class, No, Name, Email, PdfFile";
                using (var sw = new StreamWriter(csvPath, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true)))
                {
                    sw.WriteLine(header);
                }

                statusLabel.Text = statusReady;
                mailStatusLabel.Text = MailReadyText;

                if (errors.Count == 0)
                {
                    MessageBox.Show(this,
                        $"クリアしました。\n削除したPDF: {deleted} 件\nstudents.csv を初期化しました。",
                        "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(this,
                        $"一部削除できませんでした。\n削除したPDF: {deleted} 件\n失敗: {errors.Count} 件\n\n" +
                        string.Join("\n", errors.Take(10)) +
                        (errors.Count > 10 ? "\n（省略）" : "") +
                        "\n\nstudents.csv は初期化しました。",
                        "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                splitButton.Enabled = true;
                sendMailButton.Enabled = true;
            }
        }



        private async void SendMailButton_Click(object? sender, EventArgs e)
        {
            mailStatusLabel.Text = MailReadyText;

            string csvPath = Path.Combine(WorkDir, StudentCsv.DefaultFileName);

            // ★メール送信ボタン押下時にも students.csv が無ければ自動作成
            bool createdNow = false;
            try
            {
                createdNow = StudentCsv.EnsureExists(csvPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, $"students.csvの自動作成に失敗しました。\n{ex.Message}",
                    "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (createdNow)
            {
                MessageBox.Show(this,
                    $"{WorkDir} にstudents.csvを作成しました。生徒情報を入力してから、もう一度「メール送信」を押してください。",
                    "答案返却",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            // 件名・本文入力（テンプレ可）
            using var contentDlg = new MailContentDialog(
                defaultSubject: "答案返却：{Class}{No} {Name}",
                defaultBody:
@"{Name} 君

答案を返却します。添付PDFをご確認ください。

（自動送信）"
            );

            if (contentDlg.ShowDialog(this) != DialogResult.OK) return;

            string subjectTemplate = (contentDlg.SubjectTemplate ?? "").Trim();
            string bodyTemplate = contentDlg.BodyTemplate ?? "";

            if (string.IsNullOrWhiteSpace(subjectTemplate))
            {
                MessageBox.Show(this, "件名が空です。", "答案返却",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 認証ダイアログ（送信者メール＆アプリパスワード）
            using var auth = new MailAuthDialog();
            if (auth.ShowDialog(this) != DialogResult.OK) return;

            string userEmail = (auth.UserEmail ?? "").Trim();
            string appPassword = (auth.AppPassword ?? "").Trim();

            if (string.IsNullOrWhiteSpace(userEmail) || string.IsNullOrWhiteSpace(appPassword))
            {
                MessageBox.Show(this, "送信者メールアドレス／アプリパスワードが空です。",
                    "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string prevStatusText = statusLabel.Text;

            splitButton.Enabled = false;
            sendMailButton.Enabled = false;

            try
            {
                statusLabel.Text = "CSV読み込み…";
                var studentsAll = StudentCsv.Load(csvPath);

                // ★① PdfFile が空欄の行は無視して次へ（送信対象から除外）
                var students = studentsAll
                    .Where(s => !string.IsNullOrWhiteSpace(s.PdfFile))
                    .ToList();

                if (students.Count == 0)
                {
                    MessageBox.Show(this,
                        "送信対象がありません。\n（PdfFile が空欄の行は送信対象から除外されます）",
                        "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    statusLabel.Text = prevStatusText;
                    return;
                }

                // Emailが空の行は「送れない」ので警告（PdfFile空欄とは別扱い）
                var emailMissing = students.Where(s => string.IsNullOrWhiteSpace(s.Email)).ToList();
                if (emailMissing.Count > 0)
                {
                    string msg = string.Join("\n", emailMissing.Take(15).Select(s => $"{s.Class}-{s.No} {s.Name}"));
                    if (emailMissing.Count > 15) msg += $"\n…他 {emailMissing.Count - 15} 件";
                    MessageBox.Show(this,
                        "Email が空欄の行があるため送信できません。\n\n" + msg,
                        "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    statusLabel.Text = prevStatusText;
                    return;
                }

                // 添付PDFの存在チェック
                var missing = new List<string>();
                foreach (var st in students)
                {
                    string pdfPath = Path.Combine(WorkDir, st.PdfFile);
                    if (!File.Exists(pdfPath))
                        missing.Add($"{st.Class}-{st.No} {st.Name}: {st.PdfFile}");
                }

                if (missing.Count > 0)
                {
                    MessageBox.Show(this,
                        "PDFファイルが一部見つかりません:\n" + string.Join("\n", missing),
                        "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    statusLabel.Text = prevStatusText;
                    return;
                }

                // 送信前確認：スクロール可能ダイアログ
                string preview = string.Join(Environment.NewLine,
                    students.Select(s => $"{s.Email}  ←  {s.PdfFile}"));

                using var confirmDlg = new SendPreviewDialog(
                    count: students.Count,
                    fromEmail: userEmail,
                    subjectTemplate: subjectTemplate,
                    bodyTemplate: bodyTemplate,
                    addressAndAttachmentList: preview
                );

                if (confirmDlg.ShowDialog(this) != DialogResult.OK)
                {
                    statusLabel.Text = prevStatusText;
                    return;
                }

                // ログ
                string logPath = Path.Combine(WorkDir, $"send_log_{DateTime.Now:yyyyMMdd_HHmm}.csv");
                using var log = new StreamWriter(logPath, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
                await log.WriteLineAsync("Timestamp,Class,No,Name,Email,PdfFile,SubjectUsed,Result,Message");

                statusLabel.Text = "SMTP接続…";

                var result = await SmtpMailer.SendBatchAsync(
                    smtpHost: "smtp.gmail.com",
                    smtpPort: 587,
                    userEmail: userEmail,
                    appPassword: appPassword,
                    students: students,
                    workDir: WorkDir,
                    subjectTemplate: subjectTemplate,
                    bodyTemplate: bodyTemplate,
                    progress: msg => statusLabel.Text = msg,
                    writeLogLine: async line => await log.WriteLineAsync(line)
                );

                statusLabel.Text = "送信完了";
                mailStatusLabel.Text = "完了";
                MessageBox.Show(this,
                    $"送信完了：成功 {result.Success} 件／失敗 {result.Failed} 件\nログ：{logPath}",
                    "答案返却", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                statusLabel.Text = "エラー";
                mailStatusLabel.Text = MailReadyText;
                MessageBox.Show(this, ex.Message, "エラー",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                                splitButton.Enabled = true;
                sendMailButton.Enabled = true;
                // 「待機中」表示は廃止：元の表示に戻す
                statusLabel.Text = prevStatusText;
                if (mailStatusLabel.Text != "完了")
                    mailStatusLabel.Text = MailReadyText;
            }
        }
    }

    internal static class PdfSplitter
    {
        public static bool HasSplittablePdf(string workDir)
        {
            if (!Directory.Exists(workDir)) return false;

            foreach (var filePath in Directory.GetFiles(workDir, "*.pdf", SearchOption.TopDirectoryOnly))
            {
                if (IsLikelySplitOutput(filePath)) continue; // 分割後っぽいPDFは除外
                return true; // 1つでもあればOK
            }
            return false;
        }

        public static void SplitAll(string workDir, int pagesPerPart)
        {
            Directory.CreateDirectory(workDir);

            if (pagesPerPart <= 0) pagesPerPart = 1;

            foreach (var filePath in Directory.GetFiles(workDir, "*.pdf", SearchOption.TopDirectoryOnly))
            {
                if (IsLikelySplitOutput(filePath)) continue;
                SplitOne(filePath, workDir, pagesPerPart);
            }
        }

        private static void SplitOne(string filePath, string workDir, int pagesPerPart)
        {
            string baseName = Path.GetFileNameWithoutExtension(filePath);

            using PdfDocument inputPdf = PdfReader.Open(filePath, PdfDocumentOpenMode.Import);
            int pageCount = inputPdf.PageCount;
            if (pageCount <= 0) return;

            if (pagesPerPart <= 0) pagesPerPart = 1;
            if (pagesPerPart > pageCount) pagesPerPart = pageCount;

            // 安全のため一旦テンポラリに出力→揃ったら本番へ移動→最後に元PDF削除
            string tempDir = Path.Combine(workDir, $"__tmp__{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);

            try
            {
                // 生成するファイル一覧（tmp -> final）
                var outs = new List<(string tmp, string final)>();

                int partIndex = 1;

                for (int i = 0; i < pageCount; i += pagesPerPart)
                {
                    int startPage = i + 1;
                    int endPage = Math.Min(i + pagesPerPart, pageCount);

                    string suffix = $" ({partIndex})";

                    string fileName = $"{baseName}{suffix}.pdf";
                    string tmpOut = Path.Combine(tempDir, fileName);
                    string finalOut = Path.Combine(workDir, fileName);

                    using PdfDocument output = new PdfDocument();
                    for (int p = startPage; p <= endPage; p++)
                    {
                        output.AddPage(inputPdf.Pages[p - 1]);
                    }
                    output.Save(tmpOut);

                    outs.Add((tmpOut, finalOut));

                    partIndex++;
                }

                // tmp -> final
                foreach (var (tmp, final) in outs)
                {
                    if (File.Exists(final)) File.Delete(final);
                    File.Move(tmp, final);
                }

                File.Delete(filePath); // 全ページ成功後のみ削除
            }
            finally
            {
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static bool IsLikelySplitOutput(string filePath)
        {
            string name = Path.GetFileNameWithoutExtension(filePath);

            if (name.StartsWith("split", StringComparison.OrdinalIgnoreCase))
                return true;

            // (1) や (1-2) のような末尾は分割後ファイルとみなす
            return Regex.IsMatch(name, @" \(\d+(?:-\d+)?\)$");
        }
    }

    // ===== CSV =====

    public sealed class StudentRow
    {
        public string Class { get; set; } = "";
        public int No { get; set; }
        public string Name { get; set; } = "";
        public string Email { get; set; } = "";
        public string PdfFile { get; set; } = "";
    }

    public static class StudentCsv
    {
        public const string DefaultFileName = "students.csv";
        private const string HeaderLine = "Class, No, Name, Email, PdfFile";

        /// <summary>
        /// students.csv が無ければ作成します（ヘッダ1行のみ）。作成した場合 true。
        /// </summary>
        public static bool EnsureExists(string csvPath)
        {
            string? dir = Path.GetDirectoryName(csvPath);
            if (!string.IsNullOrWhiteSpace(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(csvPath)) return false;

            // Excelで開いても化けにくいよう、BOM付きUTF-8
            using var sw = new StreamWriter(csvPath, false, new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
            sw.WriteLine(HeaderLine);
            return true;
        }

        public static List<StudentRow> Load(string csvPath)
        {
            var cfg = new CsvConfiguration(CultureInfo.InvariantCulture)
            {
                HasHeaderRecord = true,
                TrimOptions = TrimOptions.Trim,
                PrepareHeaderForMatch = args => (args.Header ?? "").Trim(),
                MissingFieldFound = null,
                HeaderValidated = null,
            };

            // ★UTF-8 / CP932 を自動判定（Excel保存でShift-JISになっても読める）
            Encoding enc = DetectCsvEncoding(csvPath);

            using var reader = new StreamReader(csvPath, enc, detectEncodingFromByteOrderMarks: true);
            using var csv = new CsvReader(reader, cfg);
            return csv.GetRecords<StudentRow>().ToList();
        }

        private static Encoding DetectCsvEncoding(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);

            // UTF-8 BOM
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return new UTF8Encoding(true);

            // UTF-8として解釈し、置換文字が出るならCP932を試す
            string utf8 = new UTF8Encoding(false, false).GetString(bytes);
            if (utf8.Contains('\uFFFD'))
                return Encoding.GetEncoding(932); // CP932

            return new UTF8Encoding(false);
        }
    }

    // ===== SMTP =====

    public static class SmtpMailer
    {
        public sealed record BatchResult(int Success, int Failed);

        public static async Task<BatchResult> SendBatchAsync(
            string smtpHost,
            int smtpPort,
            string userEmail,
            string appPassword,
            List<StudentRow> students,
            string workDir,
            string subjectTemplate,
            string bodyTemplate,
            Action<string> progress,
            Func<string, Task> writeLogLine)
        {
            int ok = 0, ng = 0;

            using var client = new SmtpClient();

            await client.ConnectAsync(smtpHost, smtpPort, SecureSocketOptions.StartTls);
            await client.AuthenticateAsync(userEmail, appPassword);

            foreach (var st in students)
            {
                string ts = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                string pdfPath = Path.Combine(workDir, st.PdfFile);

                string subjectUsed = ApplyTemplate(subjectTemplate, st);

                try
                {
                    progress($"送信中… {st.Class}-{st.No} {st.Name}");

                    var message = BuildMessage(userEmail, st, pdfPath, subjectTemplate, bodyTemplate);
                    await client.SendAsync(message);

                    ok++;
                    await writeLogLine(CsvLine(ts, st.Class, st.No.ToString(), st.Name, st.Email, st.PdfFile, subjectUsed, "OK", ""));
                    await Task.Delay(200);
                }
                catch (Exception ex)
                {
                    ng++;
                    await writeLogLine(CsvLine(ts, st.Class, st.No.ToString(), st.Name, st.Email, st.PdfFile, subjectUsed, "NG", ex.Message));
                }
            }

            await client.DisconnectAsync(true);
            return new BatchResult(ok, ng);
        }

        private static MimeMessage BuildMessage(
            string fromEmail,
            StudentRow st,
            string pdfPath,
            string subjectTemplate,
            string bodyTemplate)
        {
            var msg = new MimeMessage();
            msg.From.Add(MailboxAddress.Parse(fromEmail));
            msg.To.Add(MailboxAddress.Parse(st.Email));

            msg.Subject = ApplyTemplate(subjectTemplate, st);

            var builder = new BodyBuilder
            {
                TextBody = ApplyTemplate(bodyTemplate, st)
            };

            builder.Attachments.Add(pdfPath);
            msg.Body = builder.ToMessageBody();
            return msg;
        }

        private static string ApplyTemplate(string template, StudentRow st)
        {
            return (template ?? "")
                .Replace("{Name}", st.Name ?? "")
                .Replace("{Class}", st.Class ?? "")
                .Replace("{No}", st.No.ToString())
                .Replace("{Email}", st.Email ?? "")
                .Replace("{PdfFile}", st.PdfFile ?? "");
        }

        private static string Escape(string s)
        {
            // CSVフィールドとして安全に出力する（改行を潰して1行＝1レコードに保つ）
            string t = (s ?? "").Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ");
            return "\""+ t.Replace("\"", "\"\"") + "\"";
        }

        private static string CsvLine(params string?[] fields)
            => string.Join(",", fields.Select(f => Escape(f ?? "")));
    }

    // ===== UI sizing helpers（DPI/フォント差対策）=====

    internal static class UiSizing
    {
        public static int LineHeight(Control owner) =>
            TextRenderer.MeasureText("あ", owner.Font).Height;

        public static System.Drawing.Size ClampToWorkingArea(Control owner, System.Drawing.Size desired, int margin = 80)
        {
            var wa = Screen.FromControl(owner).WorkingArea;
            int w = Math.Min(desired.Width, Math.Max(320, wa.Width - margin));
            int h = Math.Min(desired.Height, Math.Max(240, wa.Height - margin));
            return new System.Drawing.Size(w, h);
        }

        public static void FixDialogButton(Button b, Control owner, int minWidth = 110)
        {
            b.AutoSize = true;
            b.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            b.Padding = new Padding(14, 7, 14, 7);

            int textH = TextRenderer.MeasureText(b.Text, owner.Font).Height;
            int minH = textH + b.Padding.Vertical + 2;

            b.MinimumSize = new System.Drawing.Size(minWidth, minH);
            b.Margin = new Padding(6, 6, 6, 6);
        }
    }

    // ===== Dialogs =====

    // 認証入力（送信者メール＆アプリパスワード）
    public sealed class MailAuthDialog : Form
    {
        private readonly TextBox emailBox = new() { Width = 340 };
        private readonly TextBox passBox = new() { Width = 340, UseSystemPasswordChar = true };

        public string UserEmail => emailBox.Text;
        public string AppPassword => passBox.Text;

        public MailAuthDialog()
        {
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = System.Drawing.SystemFonts.MessageBoxFont;

            Text = "送信者認証（SMTP）";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "キャンセル", DialogResult = DialogResult.Cancel };
            UiSizing.FixDialogButton(ok, this);
            UiSizing.FixDialogButton(cancel, this);

            var layout = new TableLayoutPanel
            {
                AutoSize = true,
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 12, 12, 8),
                ColumnCount = 2,
                RowCount = 3
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            layout.Controls.Add(new Label { Text = "送信者メール", AutoSize = true }, 0, 0);
            layout.Controls.Add(emailBox, 1, 0);

            layout.Controls.Add(new Label { Text = "アプリパスワード", AutoSize = true }, 0, 1);
            layout.Controls.Add(passBox, 1, 1);

            var btns = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill };
            btns.Controls.Add(ok);
            btns.Controls.Add(cancel);

            layout.Controls.Add(btns, 0, 2);
            layout.SetColumnSpan(btns, 2);

            Controls.Add(layout);

            AcceptButton = ok;
            CancelButton = cancel;
        }
    }

    // 件名・本文入力ダイアログ（テンプレ可）
    public sealed class MailContentDialog : Form
    {
        private readonly TextBox subjectBox = new();
        private readonly TextBox bodyBox = new();

        public string SubjectTemplate => subjectBox.Text;
        public string BodyTemplate => bodyBox.Text;

        private static string ToCrLf(string? s) =>
            (s ?? "").Replace("\r\n", "\n").Replace("\n", "\r\n");

        private static void NormalizeTextBoxNewlines(TextBox tb)
        {
            string norm = ToCrLf(tb.Text);
            if (tb.Text == norm) return;

            int selStart = tb.SelectionStart;
            int selLen = tb.SelectionLength;

            tb.Text = norm;

            tb.SelectionStart = Math.Min(selStart, tb.TextLength);
            tb.SelectionLength = Math.Min(selLen, tb.TextLength - tb.SelectionStart);
        }

        public MailContentDialog(string defaultSubject, string defaultBody)
        {
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = System.Drawing.SystemFonts.MessageBoxFont;

            Text = "メール内容";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;

            subjectBox.Text = defaultSubject;
            subjectBox.Dock = DockStyle.Fill;

            bodyBox.Multiline = true;
            bodyBox.ScrollBars = ScrollBars.Vertical;
            bodyBox.WordWrap = true;
            bodyBox.AcceptsReturn = true;

            bodyBox.Text = ToCrLf(defaultBody);
            bodyBox.TextChanged += (_, __) => NormalizeTextBoxNewlines(bodyBox);
            bodyBox.Dock = DockStyle.Fill;

            var info = new Label
            {
                AutoSize = true,
                Text = "使える置換：{Name} {Class} {No} {Email} {PdfFile}"
            };

            var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "キャンセル", DialogResult = DialogResult.Cancel };
            UiSizing.FixDialogButton(ok, this);
            UiSizing.FixDialogButton(cancel, this);

            var btns = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft,
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 6, 0, 0)
            };
            btns.Controls.Add(ok);
            btns.Controls.Add(cancel);

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 12, 12, 6),
                ColumnCount = 1,
                RowCount = 6
            };

            layout.RowStyles.Clear();
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // info
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // subject label
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // subject
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // body label
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));     // body
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));          // buttons

            layout.Controls.Add(info, 0, 0);
            layout.Controls.Add(new Label { AutoSize = true, Text = "件名" }, 0, 1);
            layout.Controls.Add(subjectBox, 0, 2);
            layout.Controls.Add(new Label { AutoSize = true, Text = "本文" }, 0, 3);
            layout.Controls.Add(bodyBox, 0, 4);
            layout.Controls.Add(btns, 0, 5);

            Controls.Add(layout);

            AcceptButton = ok;
            CancelButton = cancel;

            int lh = UiSizing.LineHeight(this);
            var desired = new System.Drawing.Size(Math.Max(640, lh * 44), Math.Max(420, lh * 26));
            ClientSize = UiSizing.ClampToWorkingArea(this, desired, margin: 80);
            MinimumSize = new System.Drawing.Size(Math.Min(520, ClientSize.Width), Math.Min(360, ClientSize.Height));
        }
    }

    // 送信前確認（スクロール可）
    public sealed class SendPreviewDialog : Form
    {
        public SendPreviewDialog(int count, string fromEmail, string subjectTemplate, string bodyTemplate, string addressAndAttachmentList)
        {
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = System.Drawing.SystemFonts.MessageBoxFont;

            Text = "送信確認";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;

            var header = new Label
            {
                AutoSize = true,
                Text = $"この内容で {count} 件送信します。よろしいですか？\n送信者: {fromEmail}"
            };

            var subjectBox = new TextBox
            {
                ReadOnly = true,
                Text = subjectTemplate,
                Dock = DockStyle.Fill
            };

            var bodyBox = new TextBox
            {
                ReadOnly = true,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Text = bodyTemplate,
                Dock = DockStyle.Fill
            };

            var listBox = new TextBox
            {
                ReadOnly = true,
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                WordWrap = false,
                Text = addressAndAttachmentList,
                Dock = DockStyle.Fill
            };

            var ok = new Button { Text = "送信する", DialogResult = DialogResult.OK };
            var cancel = new Button { Text = "キャンセル", DialogResult = DialogResult.Cancel };
            UiSizing.FixDialogButton(ok, this, minWidth: 120);
            UiSizing.FixDialogButton(cancel, this, minWidth: 120);

            var btns = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft,
                Margin = new Padding(0, 6, 0, 0)
            };
            btns.Controls.Add(ok);
            btns.Controls.Add(cancel);

            int lh = UiSizing.LineHeight(this);
            int bodyHeight = Math.Max(8 * lh + 10, 140);

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 12, 12, 8),
                ColumnCount = 1,
                RowCount = 8
            };

            layout.RowStyles.Clear();
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // header
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // subject label
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // subject
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // body label
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, bodyHeight));    // body
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // list label
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));           // list
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));                // buttons

            layout.Controls.Add(header, 0, 0);
            layout.Controls.Add(new Label { AutoSize = true, Text = "件名" }, 0, 1);
            layout.Controls.Add(subjectBox, 0, 2);
            layout.Controls.Add(new Label { AutoSize = true, Text = "本文" }, 0, 3);
            layout.Controls.Add(bodyBox, 0, 4);
            layout.Controls.Add(new Label { AutoSize = true, Text = "宛先・添付" }, 0, 5);
            layout.Controls.Add(listBox, 0, 6);
            layout.Controls.Add(btns, 0, 7);

            Controls.Add(layout);

            AcceptButton = ok;
            CancelButton = cancel;

            var desired = new System.Drawing.Size(Math.Max(720, lh * 52), Math.Max(560, lh * 34));
            ClientSize = UiSizing.ClampToWorkingArea(this, desired, margin: 80);
            MinimumSize = new System.Drawing.Size(Math.Min(600, ClientSize.Width), Math.Min(420, ClientSize.Height));
        }
    }
}
