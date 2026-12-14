using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyVersion("0.9.8.0")]
[assembly: AssemblyFileVersion("0.9.8.0")]
[assembly: ComVisible(false)]

namespace clawSoft.clawPDF.WordAddIn
{
    // Office's COM contract; neither a PIA nor VSTO runtime is required.
    [ComVisible(true), ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, int mode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addIn,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true), Guid("D1406A4C-0FF1-4A91-A9A1-40E63A5B5ED7"), ProgId("clawPDF.WordPrint"), ClassInterface(ClassInterfaceType.None)]
    public sealed class WordPrintAddIn : IDTExtensibility2
    {
        private static readonly Guid Events = new Guid("00020A01-0000-0000-C000-000000000046");
        private delegate void BeforePrintHandler([MarshalAs(UnmanagedType.IDispatch)] object document, ref bool cancel);
        private object _word;
        private BeforePrintHandler _beforePrint;

        public void OnConnection(object application, int mode, object addIn, ref Array custom)
        {
            _word = application;
            _beforePrint = BeforePrint;
            ComEventsHelper.Combine(application, Events, 7, _beforePrint);
        }

        public void OnDisconnection(int mode, ref Array custom)
        {
            if (_word != null && _beforePrint != null)
                ComEventsHelper.Remove(_word, Events, 7, _beforePrint);
            _beforePrint = null;
            _word = null; // This Word instance belongs to the user.
        }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        private void BeforePrint(object document, ref bool cancel)
        {
            if (cancel) return;
            dynamic word = _word;
            string printer = FindPrinter((string)word.ActivePrinter);
            if (printer == null || !(bool)word.Visible) return;
            cancel = true;
            string folder = null;
            try
            {
                dynamic doc = document;
                var selection = doc.ActiveWindow.Selection.Range;
                string pages;
                bool selected;
                var choice = ChooseRange(_word, (int)selection.Information[3],
                    (int)selection.End > (int)selection.Start, out pages, out selected);
                if (choice == DialogResult.No)
                {
                    cancel = false; // Continue the original Word job, including its print settings.
                    return;
                }
                if (choice != DialogResult.OK) return;
                folder = Path.Combine(Path.GetTempPath(), "clawPDF-WordPrint-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(folder);
                string snapshot = Path.Combine(folder, "document.xml");
                // Flat OPC keeps SVG and unsaved edits; field updates happen only in the detached copy.
                var xml = selected ? (string)selection.WordOpenXML : (string)doc.WordOpenXML;
                File.WriteAllText(snapshot, xml, new UTF8Encoding(false));
                string title = (string)doc.Name;
                string executable = Path.Combine(Path.GetDirectoryName(typeof(WordPrintAddIn).Assembly.Location), "clawPDF.exe");
                Process.Start(new ProcessStartInfo(executable)
                {
                    Arguments = "/WordSnapshot=\"" + snapshot + "\" /DocumentTitle=\"" + title + "\" /PrinterName=\"" + printer + "\""
                        + (pages == null ? "" : " /WordPages=" + pages),
                    WorkingDirectory = Path.GetDirectoryName(executable),
                    UseShellExecute = false
                });
                folder = null; // The conversion process owns and removes the snapshot.
            }
            catch (Exception ex)
            {
                if (folder != null)
                {
                    File.Delete(Path.Combine(folder, "document.xml"));
                    Directory.Delete(folder);
                }
                MessageBox.Show("Word 矢量打印失败：\r\n" + ex.Message, "clawPDF", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // DocumentBeforePrint does not supply a print range. Backstage can also leave
        // the legacy dialog unchanged, so never infer permission to export all pages.
        private static DialogResult ChooseRange(object application, int currentPage, bool hasSelection,
            out string pages, out bool selected)
        {
            pages = null;
            selected = false;
            using (var window = new Form
            {
                Text = "clawPDF · 打印范围", FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false, MinimizeBox = false, StartPosition = FormStartPosition.CenterScreen,
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ShowInTaskbar = false,
                Padding = new Padding(15), AutoScaleMode = AutoScaleMode.Font
            })
            {
                var panel = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false };
                var range = new RadioButton { Text = "指定页码，例如 1,3-5", AutoSize = true };
                var numbers = new TextBox { Width = 320 };
                var current = new RadioButton { Text = "当前页（第 " + currentPage + " 页）", AutoSize = true, Enabled = currentPage > 0 };
                var selection = new RadioButton { Text = "所选内容", AutoSize = true, Enabled = hasSelection };
                var all = new RadioButton { Text = "整个文档", AutoSize = true };
                var export = new Button { Text = "导出矢量 PDF", AutoSize = true };
                var native = new Button { Text = "按 Word 设置打印", AutoSize = true, DialogResult = DialogResult.No };
                var abort = new Button { Text = "取消", AutoSize = true, DialogResult = DialogResult.Cancel };
                var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
                buttons.Controls.AddRange(new Control[] { export, native, abort });
                panel.Controls.AddRange(new Control[]
                {
                    new Label { Text = "请确认矢量 PDF 的范围（单份，每张一页）", AutoSize = true },
                    range, numbers, current, selection, all,
                    new Label { Text = "沿用 Word 的页码、份数或每张页数时，请按 Word 设置打印。", AutoSize = true, Padding = new Padding(0, 8, 0, 4) },
                    buttons
                });
                window.Controls.Add(panel);
                window.CancelButton = abort;
                numbers.TextChanged += (sender, args) => range.Checked = true;
                try
                {
                    dynamic word = application;
                    dynamic options = word.Dialogs[88]; // wdDialogFilePrint
                    switch (Convert.ToInt32(options.Range))
                    {
                        case 1: selection.Checked = hasSelection; break;
                        case 2: current.Checked = current.Enabled; break;
                        case 3: numbers.Text = options.From + "-" + options.To; break;
                        case 4: numbers.Text = Convert.ToString(options.Pages); break;
                    }
                }
                catch (COMException) { /* This Word version does not expose the previous range. */ }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }

                export.Click += (sender, args) =>
                {
                    var text = numbers.Text.Trim().Replace('，', ',').Replace('–', '-');
                    if (range.Checked && Regex.IsMatch(text, @"^[1-9][0-9]*(?:\s*-\s*[1-9][0-9]*)?(?:\s*,\s*[1-9][0-9]*(?:\s*-\s*[1-9][0-9]*)?)*$"))
                        numbers.Text = Regex.Replace(text, @"\s", "");
                    else if (!current.Checked && !selection.Checked && !all.Checked)
                    {
                        MessageBox.Show(window, "请选择导出范围或填写有效页码。", "clawPDF");
                        return;
                    }
                    window.DialogResult = DialogResult.OK;
                };

                var result = window.ShowDialog();
                if (result == DialogResult.OK)
                {
                    selected = selection.Checked;
                    if (current.Checked) pages = currentPage.ToString();
                    else if (range.Checked) pages = numbers.Text;
                }
                return result;
            }
        }

        private static string FindPrinter(string activePrinter)
        {
            if (string.IsNullOrWhiteSpace(activePrinter)) return null;
            using (var printers = Registry.LocalMachine.OpenSubKey(@"SYSTEM\CurrentControlSet\Control\Print\Printers"))
            {
                if (printers == null) return null;
                var names = printers.GetSubKeyNames();
                var name = Array.Find(names, n => string.Equals(n, activePrinter, StringComparison.OrdinalIgnoreCase));
                if (name == null)
                {
                    var suffix = Regex.Match(activePrinter, @" (?:on|在|位于|於) (?<port>[^ ]+:)$", RegexOptions.IgnoreCase);
                    if (!suffix.Success) return null;
                    var candidate = activePrinter.Substring(0, suffix.Index);
                    name = Array.Find(names, n => string.Equals(n, candidate, StringComparison.OrdinalIgnoreCase));
                    if (name == null) return null;
                    var port = suffix.Groups["port"].Value;
                    using (var queue = printers.OpenSubKey(name))
                        if (!Regex.IsMatch(port, @"^Ne[0-9]+:$", RegexOptions.IgnoreCase) &&
                            !string.Equals(port, queue?.GetValue("Port") as string, StringComparison.OrdinalIgnoreCase))
                            return null;
                }
                using (var printer = printers.OpenSubKey(name))
                    return string.Equals(printer?.GetValue("Printer Driver") as string, "clawPDF Virtual Printer",
                        StringComparison.OrdinalIgnoreCase) ? name : null;
            }
        }

        [ComRegisterFunction]
        public static void Register(Type type)
        {
            using (var key = Registry.LocalMachine.CreateSubKey(@"SOFTWARE\Microsoft\Office\Word\Addins\clawPDF.WordPrint"))
            {
                key.SetValue("FriendlyName", "clawPDF 打印组件");
                key.SetValue("Description", "保留 SVG、章节书签和目录／交叉引用跳转");
                key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                key.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
        }

        [ComUnregisterFunction]
        public static void Unregister(Type type)
        {
            Registry.LocalMachine.DeleteSubKey(@"SOFTWARE\Microsoft\Office\Word\Addins\clawPDF.WordPrint", false);
        }
    }
}
