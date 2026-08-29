using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace WordPdfWatermark
{
    internal static class Program
    {
        private static readonly HashSet<string> SupportedExtensions =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                ".doc", ".docx", ".docm", ".rtf", ".txt", ".htm", ".html",
                ".pdf",
                ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".tsv",
                ".ppt", ".pptx", ".pptm",
                ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"
            };

        [STAThread]
        private static int Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string appName = "一键转PDF加水印";
            List<string> files = new List<string>();

            foreach (string raw in args)
            {
                string p = (raw ?? "").Trim();
                if (p.Length >= 2 && p[0] == '"' && p[p.Length - 1] == '"')
                {
                    p = p.Substring(1, p.Length - 2);
                }

                if (string.IsNullOrWhiteSpace(p))
                {
                    continue;
                }

                if (!File.Exists(p))
                {
                    MessageBox.Show(
                        "文件不存在，已跳过：\r\n" + p,
                        appName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    continue;
                }

                string ext = Path.GetExtension(p).ToLowerInvariant();
                if (SupportedExtensions.Contains(ext))
                {
                    files.Add(Path.GetFullPath(p));
                }
                else
                {
                    MessageBox.Show(
                        "暂不支持这种文件格式，已跳过：\r\n" + p,
                        appName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }

            if (files.Count == 0)
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "选择要转 PDF 并加水印的文件";
                    dlg.Filter =
                        "常见文件|*.doc;*.docx;*.docm;*.rtf;*.txt;*.htm;*.html;*.pdf;*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv;*.tsv;*.ppt;*.pptx;*.pptm;*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff;*.webp|所有文件 (*.*)|*.*";
                    dlg.Multiselect = true;

                    if (dlg.ShowDialog() != DialogResult.OK)
                    {
                        MessageBox.Show("已取消。", appName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return 0;
                    }

                    files.AddRange(dlg.FileNames);
                }
            }

            string watermark = AskWatermark(appName);
            if (watermark == null)
            {
                MessageBox.Show("未输入水印文字，已取消。", appName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return 0;
            }

            string exeDir = Path.GetDirectoryName(Application.ExecutablePath);
            string ps1 = Path.Combine(exeDir, "word2pdf-watermark.ps1");
            string psExe = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.System),
                "WindowsPowerShell",
                "v1.0",
                "powershell.exe");

            if (!File.Exists(ps1))
            {
                MessageBox.Show("找不到处理脚本：\r\n" + ps1, appName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }

            if (!File.Exists(psExe))
            {
                MessageBox.Show("找不到 Windows PowerShell：\r\n" + psExe, appName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = psExe;
            psi.Arguments = BuildArguments(ps1, watermark, files);
            psi.WorkingDirectory = exeDir;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = false;
            psi.WindowStyle = ProcessWindowStyle.Normal;

            try
            {
                using (Process p = Process.Start(psi))
                {
                    p.WaitForExit();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("启动处理程序失败：\r\n" + ex.Message, appName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }

            return 0;
        }

        private static string AskWatermark(string appName)
        {
            using (Form form = new Form())
            {
                form.Text = appName;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.ClientSize = new Size(470, 178);
                form.Font = new Font("宋体", 10F);
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MinimizeBox = false;
                form.MaximizeBox = false;
                form.ShowInTaskbar = true;

                Label label = new Label();
                label.Text = "请输入水印文字（用途说明，会斜铺在每一页上）：";
                label.Location = new Point(18, 15);
                label.AutoSize = true;

                TextBox textBox = new TextBox();
                textBox.Text = "仅供内部使用，请勿外传";
                textBox.Location = new Point(20, 54);
                textBox.Size = new Size(430, 25);
                textBox.SelectAll();

                Button okButton = new Button();
                okButton.Text = "确定";
                okButton.DialogResult = DialogResult.OK;
                okButton.Location = new Point(270, 112);
                okButton.Size = new Size(82, 32);

                Button cancelButton = new Button();
                cancelButton.Text = "取消";
                cancelButton.DialogResult = DialogResult.Cancel;
                cancelButton.Location = new Point(368, 112);
                cancelButton.Size = new Size(82, 32);

                form.AcceptButton = okButton;
                form.CancelButton = cancelButton;
                form.Controls.Add(label);
                form.Controls.Add(textBox);
                form.Controls.Add(okButton);
                form.Controls.Add(cancelButton);

                if (form.ShowDialog() != DialogResult.OK)
                {
                    return null;
                }

                string value = textBox.Text.Trim();
                return string.IsNullOrEmpty(value) ? null : value;
            }
        }

        private static string BuildArguments(string ps1, string watermark, IEnumerable<string> files)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("-NoProfile -ExecutionPolicy Bypass -File ");
            sb.Append(Quote(ps1));
            sb.Append(" -Watermark ");
            sb.Append(Quote(watermark));

            foreach (string file in files)
            {
                sb.Append(' ');
                sb.Append(Quote(file));
            }

            return sb.ToString();
        }

        private static string Quote(string value)
        {
            return "\"" + value.Replace("\"", "\\\"") + "\"";
        }
    }
}
