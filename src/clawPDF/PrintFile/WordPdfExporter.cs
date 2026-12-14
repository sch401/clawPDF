using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using NLog;
using clawSoft.clawPDF.PDFProcessing;

namespace clawSoft.clawPDF.PrintFile
{
    internal static class WordPdfExporter
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        public static bool IsWordDocument(string filename)
        {
            var extension = Path.GetExtension(filename);
            return string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase)
                   || string.Equals(extension, ".docm", StringComparison.OrdinalIgnoreCase)
                   || string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsAvailable => Type.GetTypeFromProgID("Word.Application") != null;

        public static void Export(string filename, string outputFilename)
        {
            if (!IsWordDocument(filename) || !File.Exists(filename))
                throw new ArgumentException("A Word document that exists is required.", nameof(filename));

            ExportCore(filename, outputFilename);
        }

        public static void ExportSnapshot(string filename, string outputFilename)
        {
            if (!File.Exists(filename) || !string.Equals(Path.GetExtension(filename), ".xml", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A Word Flat OPC snapshot is required.", nameof(filename));
            ExportCore(filename, outputFilename);
        }

        internal static void ExportPages(string filename, string outputFilename, string pages)
        {
            if (!File.Exists(filename) || !string.Equals(Path.GetExtension(filename), ".xml", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("A Word Flat OPC snapshot is required.", nameof(filename));
            if (string.IsNullOrWhiteSpace(pages)) throw new ArgumentException("Empty page range.", nameof(pages));
            ExportCore(filename, outputFilename, pages);
        }

        private static void ExportCore(string filename, string outputFilename, string pages = null)
        {

            var wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
                throw new InvalidOperationException("Microsoft Word must be installed for native PDF export.");

            dynamic word = null;
            dynamic documents = null;
            dynamic document = null;
            try
            {
                // Use a separate Word instance so open documents and unsaved edits stay with the user.
                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = 0; // wdAlertsNone
                word.AutomationSecurity = 3; // msoAutomationSecurityForceDisable
                documents = word.Documents;
                document = documents.Open(FileName: Path.GetFullPath(filename), ConfirmConversions: false,
                    ReadOnly: true, AddToRecentFiles: false, PasswordDocument: "", PasswordTemplate: "",
                    WritePasswordDocument: "", WritePasswordTemplate: "", Visible: false,
                    OpenAndRepair: false, NoEncodingDialog: true);

                if (pages == null)
                {
                    EnableNavigation(document);
                    document.ExportAsFixedFormat(OutputFileName: Path.GetFullPath(outputFilename), ExportFormat: 17,
                        OpenAfterExport: false, OptimizeFor: 0, CreateBookmarks: 1, DocStructureTags: true,
                        UseISO19005_1: false);
                }
                else
                {
                    // Refreshing a TOC can move text between pages. Keep the snapshot's field results.
                    document.Repaginate();
                    var intervals = ParsePages(pages, (int)document.ComputeStatistics(2)); // wdStatisticPages
                    var parts = new string[intervals.Length];
                    try
                    {
                        for (int i = 0; i < intervals.Length; i++)
                        {
                            var interval = intervals[i];
                            var file = intervals.Length == 1 ? outputFilename : outputFilename + "." + i + ".pdf";
                            parts[i] = file;
                            document.ExportAsFixedFormat(OutputFileName: Path.GetFullPath(file), ExportFormat: 17,
                                OpenAfterExport: false, OptimizeFor: 0, Range: 3, From: interval.Item1, To: interval.Item2,
                                CreateBookmarks: 1, DocStructureTags: true, UseISO19005_1: false);
                            if (PDFProcessor.GetNumberOfPages(file) != interval.Item2 - interval.Item1 + 1)
                                throw new IOException("Word returned a different page count than requested.");
                        }
                        if (parts.Length > 1) PDFProcessor.JoinPageRanges(parts, outputFilename);
                    }
                    finally
                    {
                        if (parts.Length > 1)
                            foreach (var part in parts)
                                if (part != null) File.Delete(part);
                    }
                }
                if (!File.Exists(outputFilename) || new FileInfo(outputFilename).Length == 0)
                    throw new IOException("Word did not produce a PDF.");
            }
            finally
            {
                try
                {
                    if (document != null)
                        document.Close(SaveChanges: 0); // wdDoNotSaveChanges
                }
                catch (Exception ex)
                {
                    Logger.Warn(ex, "Could not close the Word export document.");
                }
                Release((object)document);
                Release((object)documents);
                try
                {
                    if (word != null)
                        word.Quit(SaveChanges: 0);
                }
                catch (Exception ex)
                {
                    Logger.Warn(ex, "Could not quit the Word export instance.");
                }
                Release((object)word);
            }
        }

        private static Tuple<int, int>[] ParsePages(string pages, int count)
        {
            return Array.ConvertAll(pages.Split(','), item =>
            {
                var bounds = item.Split('-');
                int first, last;
                if (bounds.Length > 2 || !int.TryParse(bounds[0], out first) ||
                    !int.TryParse(bounds[bounds.Length - 1], out last) ||
                    first < 1 || last < first || last > count)
                    throw new ArgumentException("Page range outside the document: " + item, nameof(pages));
                return Tuple.Create(first, last);
            });
        }

        private static void EnableNavigation(dynamic document)
        {
            dynamic fields = document.Fields;
            try
            {
                // Work backwards: updating a TOC may replace its nested fields.
                for (var index = (int)fields.Count; index >= 1; index--)
                {
                    dynamic field = fields[index];
                    dynamic codeRange = null;
                    try
                    {
                        int type = field.Type;
                        // REF, TOC, PAGEREF and NOTEREF all support the hyperlink switch.
                        if (type != 3 && type != 13 && type != 37 && type != 72)
                            continue;
                        if ((bool)field.Locked)
                            continue;
                        codeRange = field.Code;
                        string code = codeRange.Text;
                        if (!Regex.IsMatch(code, @"(?:^|\s)\\h(?=\s|$)", RegexOptions.IgnoreCase))
                            codeRange.Text = code.TrimEnd() + @" \h ";
                        if (!(bool)field.Update())
                            Logger.Warn("Word could not update navigation field: {0}", code);
                    }
                    finally
                    {
                        Release((object)codeRange);
                        Release((object)field);
                    }
                }
                document.Repaginate();
            }
            finally
            {
                Release((object)fields);
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.FinalReleaseComObject(value);
        }
    }
}
