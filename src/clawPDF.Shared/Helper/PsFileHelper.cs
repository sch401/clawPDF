using System;
using System.Diagnostics;
using System.IO;
using clawSoft.clawPDF.Core.Jobs;
using NLog;

namespace clawSoft.clawPDF.Shared.Helper
{
    public static class PsFileHelper
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        /// <summary>
        ///     Create unique job folder in spool folder and copy ps file to it.
        ///     Create inf file from ps file.
        /// </summary>
        /// <returns>inf file in spool folder</returns>
        public static string TransformToInfFile(string psFile, string spoolFolder, string printerName = "clawPDF")
        {
            if (string.IsNullOrEmpty(psFile)) return "";
            return TransformToInfFile(psFile, spoolFolder, new SourceFileInfo
            {
                PrinterName = printerName,
                OriginalFile = Path.GetFullPath(psFile),
                DocumentTitle = Path.GetFileNameWithoutExtension(psFile),
                TotalPages = 1
            });
        }

        public static string TransformToInfFile(string input, string spoolFolder, SourceFileInfo source)
        {
            if (!File.Exists(input)) return "";

            // Concurrent Word snapshots all have the same base name.
            var folder = Path.Combine(spoolFolder, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                source.Filename = Path.Combine(folder, "input" + Path.GetExtension(input));
                File.Copy(input, source.Filename);
                source.Author = Environment.UserName;
                source.ClientComputer = Environment.MachineName;
                source.Copies = 1;
                source.SessionId = Process.GetCurrentProcess().SessionId;
                source.Type = JobType.PsJob;
                source.WinStation = Environment.GetEnvironmentVariable("SESSIONNAME");

                var job = new JobInfo();
                job.SourceFiles.Add(source);
                // Startup scans *.inf. Publish only after the PDF and all metadata are ready.
                var inf = Path.Combine(folder, "job.inf");
                job.SaveInf(inf + ".pending");
                File.Move(inf + ".pending", inf);
                return inf;
            }
            catch (Exception ex)
            {
                Logger.Error(ex, "Could not spool the print job.");
                Directory.Delete(folder, true);
                return "";
            }
        }
    }
}
