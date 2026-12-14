using System;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using clawSoft.clawPDF.Core.Jobs;
using clawSoft.clawPDF.PDFProcessing;
using clawSoft.clawPDF.Shared.Helper;
using clawSoft.clawPDF.Utilities;
using clawSoft.clawPDF.Utilities.Process;
using NLog;

namespace clawSoft.clawPDF.PrintFile
{
    internal enum PrintType
    {
        Print,
        PrintTo,
        ExportWordPdf,
        DirectImport,
        Unprintable
    }

    /// <summary>
    ///     The PrintCommand class provides a way to print a file with clawPDF
    /// </summary>
    internal class PrintCommand
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        /// <summary>
        ///     Create a new PrintCommand for the given file
        /// </summary>
        /// <param name="filename">The full path to the file that shall be printed</param>
        /// <param name="printer">The printer the command will print to</param>
        public PrintCommand(string filename, string printer)
        {
            if (filename == null)
                throw new ArgumentNullException(nameof(filename));

            Filename = filename;
            Printer = printer;

            if (!File.Exists(filename))
            {
                CommandType = PrintType.Unprintable;
                return;
            }

            var extension = Path.GetExtension(filename);
            if (string.IsNullOrEmpty(extension))
            {
                CommandType = PrintType.Unprintable;
                return;
            }

            if (WordPdfExporter.IsWordDocument(filename))
            {
                CommandType = WordPdfExporter.IsAvailable ? PrintType.ExportWordPdf : PrintType.Unprintable;
                return;
            }

            if (extension.Equals(".pdf", StringComparison.OrdinalIgnoreCase) ||
                extension.Equals(".ps", StringComparison.OrdinalIgnoreCase))
            {
                CommandType = PrintType.DirectImport;
                return;
            }

            if (!SupportsPrint() && !SupportsPrintTo())
                CommandType = PrintType.Unprintable;
            else
                CommandType = SupportsPrintTo() ? PrintType.PrintTo : PrintType.Print;
        }

        public ProcessWrapperFactory ProcessWrapperFactory { get; set; } = new ProcessWrapperFactory();

        public PrintType CommandType { get; }

        public string Filename { get; }

        public bool Successful { get; private set; }

        public bool IsPrintable => CommandType != PrintType.Unprintable;

        public bool RequiresDefaultPrinter => CommandType == PrintType.Print;

        public string Printer { get; }
        public string WordPages { get; set; }
        public string OutputDirectory { get; set; }
        public string ProfileGuid { get; set; }

        /// <summary>
        ///     Prints the file.
        /// </summary>
        /// <returns>true, if printing was successful</returns>
        public bool Print()
        {
            return Print(TimeSpan.FromSeconds(60));
        }

        /// <summary>
        ///     Prints the file.
        /// </summary>
        /// <param name="processTimeout">The timespan to wait for the process to finish</param>
        /// <returns>true, if printing was successful</returns>
        public bool Print(TimeSpan processTimeout)
        {
            Successful = false;
            if (CommandType == PrintType.Unprintable)
                throw new InvalidOperationException("File is not printable");

            if (CommandType == PrintType.ExportWordPdf || CommandType == PrintType.DirectImport)
            {
                try
                {
                    if (CommandType == PrintType.DirectImport)
                        Submit(Filename, null, Path.GetExtension(Filename).Equals(".pdf", StringComparison.OrdinalIgnoreCase)
                            ? PDFProcessor.GetNumberOfPages(Filename) : 1);
                    else
                        ExportWordPdf();
                    Successful = true;
                }
                catch (Exception ex)
                {
                    Logger.Error(ex, "Could not submit the document.");
                    return false;
                }
                return Successful;
            }

            var printerHelper = new PrinterHelper();
            if (CommandType == PrintType.Print && Printer != printerHelper.GetDefaultPrinter())
                throw new InvalidOperationException("The default printer needs to be set in order to print this file");

            var printFile = string.IsNullOrEmpty(ProfileGuid) && string.IsNullOrEmpty(OutputDirectory)
                ? Filename : PrepareShellPrint(JobInfoQueue.Instance.TempFolder);
            var p = ProcessWrapperFactory.BuildProcessWrapper(new ProcessStartInfo(printFile));

            if (SupportsPrintTo())
            {
                p.StartInfo.Verb = "Printto";
                p.StartInfo.Arguments = "\"" + Printer + "\"";
            }
            else
            {
                p.StartInfo.Verb = "Print";
            }

            try
            {
                p.Start();
                p.WaitForExit(processTimeout);

                if (!p.HasExited)
                {
                    Logger.Warn("Process was not finishing after {0} seconds, killing it now...",
                        processTimeout.TotalSeconds);
                    p.Kill();
                }
                else
                {
                    Successful = true;
                }
            }
            catch (Exception ex)
            {
                Logger.Error("Exception during print process"
                             + "\r\nType: " + ex.GetType()
                             + "\r\nMessage: " + ex.Message
                );
                return false;
            }
            finally
            {
                if (!Successful && printFile != Filename)
                    CleanShellPrint(printFile);
            }

            return Successful;
        }

        public bool PrintWordSnapshot(string documentTitle)
        {
            try
            {
                ExportWordPdf(documentTitle);
                return true;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "Word print snapshot export failed.");
                return false;
            }
        }

        private void ExportWordPdf(string documentTitle = null)
        {
            var tempFolder = Path.Combine(Path.GetTempPath(), "clawPDF-Word-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempFolder);
            var pdfFile = Path.Combine(tempFolder, "document.pdf");
            try
            {
                if (documentTitle == null)
                    WordPdfExporter.Export(Filename, pdfFile);
                else if (WordPages != null)
                    WordPdfExporter.ExportPages(Filename, pdfFile, WordPages);
                else
                    WordPdfExporter.ExportSnapshot(Filename, pdfFile);
                Submit(pdfFile, documentTitle, PDFProcessor.GetNumberOfPages(pdfFile));
            }
            finally
            {
                try
                {
                    File.Delete(pdfFile);
                    Directory.Delete(tempFolder);
                }
                catch (IOException ex)
                {
                    Logger.Warn(ex, "Could not remove temporary Word export files.");
                }
            }
        }

        private void Submit(string input, string snapshotTitle, int pages)
        {
            var title = Path.GetFileName(snapshotTitle ?? Filename);
            if (snapshotTitle == null || WordPdfExporter.IsWordDocument(title))
                title = Path.GetFileNameWithoutExtension(title);

            var source = new SourceFileInfo
            {
                PrinterName = Printer,
                DocumentTitle = title,
                OriginalFile = snapshotTitle == null ? Path.GetFullPath(Filename) : null,
                TotalPages = pages,
                OutputDirectory = OutputDirectory,
                ProfileGuid = ProfileGuid
            };
            var infFile = PsFileHelper.TransformToInfFile(input, JobInfoQueue.Instance.SpoolFolder, source);
            if (string.IsNullOrEmpty(infFile))
                throw new IOException("Could not queue the document.");

            try
            {
                var executable = typeof(PrintCommand).Assembly.Location;
                ProcessWrapperFactory.BuildProcessWrapper(new ProcessStartInfo(executable)
                {
                    Arguments = "/InfoDataFile=\"" + infFile + "\"",
                    WorkingDirectory = Path.GetDirectoryName(executable),
                    UseShellExecute = false
                }).Start();
            }
            catch
            {
                new JobInfo(infFile).Delete(true);
                throw;
            }
        }

        // A shell print verb crosses into another application. Correlate the returning
        // driver job by its unique filename, never by whichever print job arrives first.
        private string PrepareShellPrint(string tempFolder)
        {
            var id = "clawPDF_" + Guid.NewGuid().ToString("N");
            var folder = Path.Combine(tempFolder, id);
            Directory.CreateDirectory(folder);
            var copy = Path.Combine(folder, id + Path.GetExtension(Filename));
            try
            {
                File.Copy(Filename, copy);
                File.WriteAllLines(Path.Combine(folder, "options.txt"),
                    new[] { Printer, Path.GetFullPath(Filename), ProfileGuid, OutputDirectory });
                return copy;
            }
            catch
            {
                CleanShellPrint(copy);
                throw;
            }
        }

        internal static void ApplyShellOptions(JobInfo job, string tempFolder)
        {
            var source = job.SourceFiles[0];
            var match = Regex.Match(source.DocumentTitle ?? "", @"clawPDF_[a-f0-9]{32}", RegexOptions.IgnoreCase);
            if (!match.Success) return;
            var folder = Path.Combine(tempFolder, match.Value);
            var options = Path.Combine(folder, "options.txt");
            if (!File.Exists(options)) return;
            var values = File.ReadAllLines(options);
            if (values.Length != 4 || !string.Equals(values[0], source.PrinterName, StringComparison.OrdinalIgnoreCase)) return;
            source.OriginalFile = values[1];
            source.DocumentTitle = Path.GetFileNameWithoutExtension(source.OriginalFile);
            job.Metadata.PrintJobName = source.DocumentTitle;
            source.ProfileGuid = values[2];
            source.OutputDirectory = values[3];
            job.SaveInf();
            CleanShellPrint(Path.Combine(folder, match.Value + Path.GetExtension(source.OriginalFile)));
        }

        private static void CleanShellPrint(string copy)
        {
            try
            {
                var folder = Path.GetDirectoryName(copy);
                File.Delete(copy);
                File.Delete(Path.Combine(folder, "options.txt"));
                Directory.Delete(folder);
            }
            catch (IOException ex)
            {
                // The print handler may still hold the file. Normal temp cleanup retries later.
                Logger.Debug(ex, "Shell print copy is still in use.");
            }
        }

        private bool SupportsPrint()
        {
            return FileUtil.Instance.FileAssocHasPrint(Path.GetExtension(Filename));
        }

        private bool SupportsPrintTo()
        {
            return FileUtil.Instance.FileAssocHasPrintTo(Path.GetExtension(Filename));
        }
    }
}
