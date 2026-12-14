using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using clawSoft.clawPDF.PDFProcessing;
using clawSoft.clawPDF.Core.Jobs;
using clawSoft.clawPDF.Core.Settings;
using clawSoft.clawPDF.Core.Settings.Enums;
using clawSoft.clawPDF.Shared.Helper;
using clawSoft.clawPDF.Utilities.Process;

internal static class WordPdfRegression
{
    private sealed class TempFolders : ITempFolderProvider
    {
        public string TempFolder { get; set; }
    }

    private sealed class CaptureProcessFactory : ProcessWrapperFactory
    {
        public ProcessStartInfo Submitted { get; private set; }

        private sealed class CaptureProcess : ProcessWrapper
        {
            private readonly Action<ProcessStartInfo> _capture;
            public CaptureProcess(ProcessStartInfo info, Action<ProcessStartInfo> capture) : base(info) { _capture = capture; }
            public override void Start() { _capture(StartInfo); }
        }

        public override ProcessWrapper BuildProcessWrapper(ProcessStartInfo info)
        {
            return new CaptureProcess(info, submitted => Submitted = submitted);
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            var folder = Path.GetFullPath(args[0]);
            Directory.CreateDirectory(folder);
            var source = args.Length > 1 ? Path.GetFullPath(args[1]) : Path.Combine(folder, "SVG-navigation.DOCX");
            Assert(File.Exists(source), "Provide a Word document or run create_word_fixture.py first");
            Console.WriteLine("Exporting the fixture with Word...");
            var hash = Hash(source);
            var assembly = Assembly.LoadFrom(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "clawPDF.exe"));
            var exporter = assembly.GetType("clawSoft.clawPDF.PrintFile.WordPdfExporter", true);
            var snapshotMode = args.Length > 2 && args[2] == "--snapshot";
            var input = source;
            bool checks = args.Contains("--checks");
            if (snapshotMode)
            {
                input = Path.Combine(folder, "document.xml");
                dynamic word = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
                dynamic doc = null;
                try
                {
                    word.Visible = false;
                    word.AutomationSecurity = 3;
                    doc = word.Documents.Open(source, ReadOnly: true, AddToRecentFiles: false);
                    File.WriteAllText(input, (string)doc.WordOpenXML, new UTF8Encoding(false));
                    if (checks)
                        File.WriteAllText(Path.Combine(folder, "selection.xml"), (string)doc.Range(0, 8).WordOpenXML, new UTF8Encoding(false));
                }
                finally
                {
                    if (doc != null)
                    {
                        try { doc.Close(SaveChanges: 0); }
                        catch (COMException) { }
                        Marshal.ReleaseComObject((object)doc);
                    }
                    try { word.Quit(SaveChanges: 0); }
                    catch (COMException) { /* Word can exit when its last automation document closes. */ }
                    Marshal.ReleaseComObject((object)word);
                }
            }
            Assert((bool)exporter.GetMethod("IsWordDocument").Invoke(null, new object[] { source }), "Uppercase DOCX detection");
            Assert(!(bool)exporter.GetMethod("IsWordDocument").Invoke(null, new object[] { "figure.svg" }), "Non-Word type detection");
            var export = exporter.GetMethod(snapshotMode ? "ExportSnapshot" : "Export");
            var wordPdf = Path.Combine(folder, "word-native.pdf");
            export.Invoke(null, new object[] { input, wordPdf });
            Assert(hash == Hash(source), "Source document unchanged");

            var commandType = assembly.GetType("clawSoft.clawPDF.PrintFile.PrintCommand", true);
            var command = Activator.CreateInstance(commandType, new object[] { input, "clawPDF" });
            if (!snapshotMode) Assert(commandType.GetProperty("CommandType").GetValue(command).ToString() == "ExportWordPdf", "Shared Word route");
            Assert(!(bool)commandType.GetProperty("RequiresDefaultPrinter").GetValue(command), "Word route leaves default printer unchanged");
            try
            {
                export.Invoke(null, new object[] { Path.Combine(folder, "missing.docx"), Path.Combine(folder, "missing.pdf") });
                throw new Exception("Missing input was accepted");
            }
            catch (TargetInvocationException ex)
            {
                Assert(ex.InnerException is ArgumentException, "Missing input is rejected before Word starts");
            }

            Console.WriteLine("Submitting through the shared Word command...");
            // Keep the test job out of the user's real spool; intercept only the UI process launch.
            var queueType = assembly.GetType("clawSoft.clawPDF.JobInfoQueue", true);
            var queue = queueType.GetProperty("Instance").GetValue(null);
            var testSpool = Path.Combine(folder, "submission");
            queueType.GetField("<SpoolFolder>k__BackingField", BindingFlags.Instance | BindingFlags.NonPublic).SetValue(queue, testSpool);
            var capture = new CaptureProcessFactory();
            commandType.GetProperty("ProcessWrapperFactory").SetValue(command, capture);
            commandType.GetProperty("OutputDirectory").SetValue(command, folder);
            commandType.GetProperty("ProfileGuid").SetValue(command, "DefaultGuid");
            Assert(snapshotMode
                ? (bool)commandType.GetMethod("PrintWordSnapshot").Invoke(command, new object[] { source })
                : (bool)commandType.GetMethod("Print", new[] { typeof(TimeSpan) }).Invoke(command, new object[] { TimeSpan.FromSeconds(60) }), "Word command submission");
            Assert(capture.Submitted != null && capture.Submitted.FileName == assembly.Location, "Queue uses the new executable");
            var inf = capture.Submitted.Arguments.Substring("/InfoDataFile=".Length).Trim('"');
            Assert(Path.GetFullPath(inf).StartsWith(testSpool + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase), "Test job confined to its spool");
            var info = new JobInfo(inf);
            Assert(info.SourceFiles[0].DocumentTitle == Path.GetFileNameWithoutExtension(source) && info.SourceFiles[0].TotalPages == clawSoft.clawPDF.PDFProcessing.PDFProcessor.GetNumberOfPages(wordPdf), "Source title and page count queued");
            Assert(File.Exists(info.SourceFiles[0].Filename), "Queued PDF survives export temporary cleanup");
            Assert(hash == Hash(source), "Source unchanged after command submission");
            Console.WriteLine("Converting the submitted PDF through clawPDF...");
            Assert(info.Metadata.PrintJobName == Path.GetFileNameWithoutExtension(source), "Title omits directories");
            Assert(info.SourceFiles[0].OutputDirectory == folder && info.SourceFiles[0].ProfileGuid == "DefaultGuid", "Per-job settings");
            if (!snapshotMode) Assert(info.SourceFiles[0].OriginalFile == source, "Input path token preserved");
            info.Metadata.Author = "";
            var profile = new ConversionProfile { OutputFormat = OutputFormat.Pdf, OpenViewer = false };
            profile.AutoSave.Enabled = true;
            profile.AutoSave.EnsureUniqueFilenames = false;
            var job = new GhostscriptJob(info, profile, new TempFolders { TempFolder = Path.Combine(folder, "jobs") }, new JobTranslations());
            job.AutoCleanUp = false;
            job.InitMetadata();
            Assert(job.ComposeOutputFilename() == Path.GetFileNameWithoutExtension(source) + ".pdf", "Default filename excludes the local path");
            job.OutputFilenameTemplate = Path.Combine(folder, "clawpdf-converted.pdf");
            Assert(job.RunJob() == JobState.Succeeded, "Existing conversion pipeline: " + job.ErrorMessage);
            Assert(job.OutputFiles.Count == 1 && File.Exists(job.OutputFiles[0]), "Final PDF exists");
            if (checks)
            {
                CheckJobs(assembly, queue, folder, testSpool, wordPdf, info);
                if (snapshotMode)
                {
                    var exportPages = exporter.GetMethod("ExportPages", BindingFlags.Static | BindingFlags.NonPublic);
                    exportPages.Invoke(null, new object[] { input, Path.Combine(folder, "page2.pdf"), "2" });
                    exportPages.Invoke(null, new object[] { input, Path.Combine(folder, "ranges.pdf"), "3,1-2" });
                    export.Invoke(null, new object[] { Path.Combine(folder, "selection.xml"), Path.Combine(folder, "selection.pdf") });
                    var parse = exporter.GetMethod("ParsePages", BindingFlags.Static | BindingFlags.NonPublic);
                    foreach (var invalid in new[] { "", "0", "3-2", "4", "1,", "1--2" })
                    {
                        try { parse.Invoke(null, new object[] { invalid, 3 }); throw new Exception("Accepted " + invalid); }
                        catch (TargetInvocationException ex) { Assert(ex.InnerException is ArgumentException, "Invalid page range"); }
                    }
                    Console.WriteLine("PASS: page, disjoint ranges, selection and rejected invalid page numbers");
                }
            }
            info.Delete(true);
            Console.WriteLine("PASS: native export, source preservation, Word routing, queue submission, missing input, conversion pipeline");
            Console.WriteLine(wordPdf);
            Console.WriteLine(job.OutputFiles[0]);
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private sealed class FailedJob : AbstractJob
    {
        public FailedJob(JobInfo info) : base(info, new ConversionProfile(), new JobTranslations()) { }
        public override event EventHandler<QueryPasswordEventArgs> OnRetypeSmtpPassword { add { } remove { } }
        protected override JobState RunJobWork() { return JobState.Failed; }
    }

    private static void CheckJobs(Assembly assembly, object queue, string folder, string spool, string pdf, JobInfo info)
    {
        var settings = new clawPDFSettings(null);
        settings.ApplicationSettings.PrimaryPrinter = "clawPDF";
        settings.ConversionProfiles.Add(new ConversionProfile { Guid = ProfileGuids.DEFAULT_PROFILE_GUID, OpenViewer = false });
        const BindingFlags hidden = BindingFlags.NonPublic | BindingFlags.Instance;
        assembly.GetType("clawSoft.clawPDF.Helper.SettingsHelper").GetField("_settings", BindingFlags.NonPublic | BindingFlags.Static).SetValue(null, settings);
        var factory = Activator.CreateInstance(assembly.GetType("clawSoft.clawPDF.Startup.AppStartFactory"));
        var parse = factory.GetType().GetMethod("CreateApplicationStart", new[] { typeof(string[]) });
        var start = parse.Invoke(factory, new object[] { new[] { "/WordSnapshot=document.xml" } });
        Assert((string)start.GetType().GetProperty("SnapshotTitle", hidden).GetValue(start) == "Word document", "Missing snapshot title");

        var jobs = new string[12];
        Parallel.For(0, jobs.Length, i =>
        {
            var item = new SourceFileInfo { DocumentTitle = "same", PrinterName = "clawPDF", TotalPages = 3,
                OutputDirectory = Path.Combine(folder, "target" + i), ProfileGuid = "profile" + i };
            jobs[i] = PsFileHelper.TransformToInfFile(pdf, spool, item);
        });
        Assert(jobs.Distinct().Count() == jobs.Length, "Same name collisions");
        var add = queue.GetType().GetMethod("Add", new[] { typeof(string) });
        Parallel.For(0, jobs.Length * 2, i => add.Invoke(queue, new object[] { jobs[i % jobs.Length] }));
        var queued = (System.Collections.Generic.IList<IJobInfo>)queue.GetType().GetProperty("JobInfos").GetValue(queue);
        Assert(queued.Count == jobs.Length && queued.Select(j => j.InfFile).Distinct().Count() == jobs.Length,
            "Concurrent scan and pipe notifications must produce one entry per job");
        var remove = queue.GetType().GetMethod("Remove", new[] { typeof(IJobInfo) });
        foreach (var entry in queued.ToArray()) remove.Invoke(queue, new object[] { entry });
        for (int i = 0; i < jobs.Length; i++)
        {
            var job = new JobInfo(jobs[i]);
            var file = job.SourceFiles.Single();
            Assert(File.Exists(file.Filename) && file.OutputDirectory == Path.Combine(folder, "target" + i)
                && file.ProfileGuid == "profile" + i, "Metadata mixed across jobs");
            var testJob = new FailedJob(job);
            testJob.InitMetadata();
            var auto = Activator.CreateInstance(assembly.GetType("clawSoft.clawPDF.Workflow.AutoSaveWorkflow"), testJob, settings);
            auto.GetType().GetMethod("QueryTargetFile", hidden).Invoke(auto, null);
            Assert(Path.GetDirectoryName(testJob.OutputFilenameTemplate) == file.OutputDirectory, "Autosave used another job's directory");
            if (i == 0)
            {
                var failed = new FailedJob(job);
                var com = Activator.CreateInstance(assembly.GetType("clawSoft.clawPDF.COM.PrintJob"), hidden, null, new object[] { failed, queue }, null);
                com.GetType().GetMethod("ConvertTo").Invoke(com, new object[] { Path.Combine(folder, "failed.pdf") });
                Assert(failed.Completed && !failed.Success && (bool)com.GetType().GetProperty("IsFinished").GetValue(com)
                    && !(bool)com.GetType().GetProperty("IsSuccessful").GetValue(com)
                    && (string)com.GetType().GetProperty("ConversionState").GetValue(com) == "Failed", "COM failure state");
            }
            else job.Delete(true);
        }
        var command = assembly.GetType("clawSoft.clawPDF.PrintFile.PrintCommand");
        var temp = Path.Combine(folder, "shell");
        var shell = Activator.CreateInstance(command, new object[] { pdf, "clawPDF" });
        command.GetProperty("OutputDirectory").SetValue(shell, folder);
        command.GetProperty("ProfileGuid").SetValue(shell, "DefaultGuid");
        var tagged = (string)command.GetMethod("PrepareShellPrint", hidden).Invoke(shell, new object[] { temp });
        var driverInfo = new JobInfo(PsFileHelper.TransformToInfFile(pdf, spool, "clawPDF"));
        var apply = command.GetMethod("ApplyShellOptions", BindingFlags.Static | BindingFlags.NonPublic);
        apply.Invoke(null, new object[] { driverInfo, temp });
        Assert(string.IsNullOrEmpty(driverInfo.SourceFiles[0].OutputDirectory), "Unrelated job took pending output path");
        driverInfo.SourceFiles[0].DocumentTitle = "Application - " + Path.GetFileName(tagged);
        apply.Invoke(null, new object[] { driverInfo, temp });
        Assert(new JobInfo(driverInfo.InfFile).SourceFiles[0].OutputDirectory == folder && !File.Exists(tagged), "Shell job did not receive its own options");
        driverInfo.Delete(true);
        Console.WriteLine("PASS: missing title, COM failure, 12 jobs, 24 notifications, output directories and shell correlation");

        var profile = new ConversionProfile { OutputFormat = OutputFormat.PdfA2B, OpenViewer = false };
        profile.AutoSave.Enabled = true;
        profile.AutoSave.EnsureUniqueFilenames = false;
        var archive = new GhostscriptJob(info, profile, new TempFolders { TempFolder = Path.Combine(folder, "jobs") }, new JobTranslations());
        archive.AutoCleanUp = false;
        archive.OutputFilenameTemplate = Path.Combine(folder, "archive.pdf");
        Assert(archive.RunJob() == JobState.Succeeded && PDFProcessor.GetNumberOfPages(archive.OutputFiles.Single()) == 3, "PDF/A output " + archive.ErrorMessage);
        using (var document = new iText.Kernel.Pdf.PdfDocument(new iText.Kernel.Pdf.PdfReader(archive.OutputFiles.Single())))
        {
            var metadata = Encoding.UTF8.GetString(document.GetXmpMetadata() ?? new byte[0]);
            Assert(metadata.Contains("pdfaid:part") && metadata.Contains("pdfaid:conformance"), "PDF/A metadata missing");
        }
        Console.WriteLine("PASS: three page PDF/A output and XMP identification");

        var cert = Path.Combine(folder, "test.pfx");
        if (!File.Exists(cert)) return;
        profile.OutputFormat = OutputFormat.Pdf;
        profile.PdfSettings.Signature.Enabled = true;
        profile.PdfSettings.Signature.CertificateFile = cert;
        profile.PdfSettings.Signature.TimeServerUrl = "";
        var signed = Path.Combine(folder, "signed.pdf");
        File.Copy(pdf, signed, true);
        var passwords = new JobPasswords { PdfSignaturePassword = "temporary" };
        PDFProcessor.ProcessPDF(signed, profile, passwords);
        using (var doc = new iText.Kernel.Pdf.PdfDocument(new iText.Kernel.Pdf.PdfReader(signed)))
        {
            var signatures = new iText.Signatures.SignatureUtil(doc);
            var name = signatures.GetSignatureNames().Single();
            Assert(signatures.SignatureCoversWholeDocument(name) && signatures.ReadSignatureData(name).VerifySignatureIntegrityAndAuthenticity(), "Signature integrity");
        }
        var original = Hash(signed);
        passwords.PdfSignaturePassword = "invalid";
        try { PDFProcessor.ProcessPDF(signed, profile, passwords); throw new Exception("Accepted incorrect certificate password"); }
        catch (ProcessingException) { Assert(original == Hash(signed), "Failed signing preserves the input"); }
        Console.WriteLine("PASS: valid signature, failed signing leaves the original unchanged");
    }

    private static string Hash(string file)
    {
        using (var hash = SHA256.Create())
        using (var stream = File.OpenRead(file))
            return BitConverter.ToString(hash.ComputeHash(stream));
    }

    private static void Assert(bool result, string check)
    {
        if (!result) throw new Exception("FAIL: " + check);
    }
}
