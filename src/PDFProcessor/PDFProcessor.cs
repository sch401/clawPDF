using clawSoft.clawPDF.Core.Settings;
using clawSoft.clawPDF.Core.Settings.Enums;
using clawSoft.clawPDF.Utilities;
using iText.Kernel.Pdf;
using iText.Kernel.Pdf.Navigation;
using iText.Signatures;
using NLog;
using System;
using System.IO;
using System.Linq;
using System.Text;

namespace clawSoft.clawPDF.PDFProcessing
{
    public static class PDFProcessor
    {
        private static readonly Logger Logger = LogManager.GetCurrentClassLogger();

        /// <summary>
        ///     Determine PDF-Version according to settings in conversion profile.
        /// </summary>
        /// <param name="profile">ConversionProfile</param>
        /// <returns>PDF Version as string, i.e. 1.6</returns>
        public static string DeterminePdfVersion(ConversionProfile profile)
        {
            var pdfVersion = "1.4";
            if (profile.PdfSettings.Security.Enabled &&
                (profile.PdfSettings.Security.EncryptionLevel == EncryptionLevel.Aes128Bit || profile.PdfSettings.Security.EncryptionLevel == EncryptionLevel.Aes256Bit))
                pdfVersion = "1.6";
            return pdfVersion;
        }

        /// <summary>
        ///     Determines number of pages in PDF file
        /// </summary>
        /// <param name="pdfFile">Full path to PDF file</param>
        /// <returns>Number of pages in pdf file</returns>
        public static int GetNumberOfPages(string pdfFile)
        {
            using (var document = new PdfDocument(new PdfReader(pdfFile)))
                return document.GetNumberOfPages();
        }

        public static void JoinPageRanges(string[] files, string destination)
        {
            using (var result = new PdfDocument(new PdfWriter(destination)))
            {
                result.InitializeOutlines();
                foreach (var file in files)
                    using (var source = new PdfDocument(new PdfReader(file)))
                        source.CopyPagesTo(1, source.GetNumberOfPages(), result);
            }
        }

        /// <summary>
        ///     Check if processing is required.
        ///     Therefore the output format must be pdf and security or background page or signing must be enabled.
        /// </summary>
        /// <param name="profile">Profile with PDF settings</param>
        /// <returns>True if processing is required</returns>
        public static bool ProcessingRequired(ConversionProfile profile)
        {
            switch (profile.OutputFormat)
            {
                case OutputFormat.Pdf:
                case OutputFormat.PdfA1B:
                case OutputFormat.PdfA2B:
                case OutputFormat.PdfA3B:
                case OutputFormat.PdfImage32:
                case OutputFormat.PdfImage24:
                case OutputFormat.PdfImage8:
                case OutputFormat.PdfOCR32:
                case OutputFormat.PdfOCR24:
                case OutputFormat.PdfOCR8:
                case OutputFormat.PdfX:
                    return profile.PdfSettings.Security.Enabled
                           || profile.BackgroundPage.Enabled
                           || profile.PdfSettings.Signature.Enabled;
            }

            return false;
        }

        /// <summary>
        ///     Apply background, encryption and signature to the PDF produced by Ghostscript.
        /// </summary>
        /// <param name="pdfFile"></param>
        /// <param name="profile"></param>
        /// <param name="jobPasswords"></param>
        public static void ProcessPDF(string pdfFile, ConversionProfile profile, JobPasswords jobPasswords)
        {
            if (!ProcessingRequired(profile))
            {
                Logger.Debug("No processing required.");
                return;
            }

            Logger.Debug("Start processing of " + pdfFile);

            if (!File.Exists(pdfFile))
                throw new ProcessingException("File in PdfProcessor does not exist: " + pdfFile, 26100);

            try
            {
                DoProcessPDF(pdfFile, profile, jobPasswords);
            }
            catch (ProcessingException)
            {
                throw;
            }
            catch (Exception ex)
            {
                Logger.Error(ex.GetType() + " while processing file:" + pdfFile + Environment.NewLine + ex.Message);
                throw new ProcessingException(
                    ex.GetType() + " while processing file:" + pdfFile + Environment.NewLine + ex.Message, 26999);
            }
        }

        private static void DoProcessPDF(string pdfFile, ConversionProfile profile, JobPasswords jobPasswords)
        {
            // Keep the Ghostscript output until the last requested operation has succeeded.
            var staging = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(pdfFile)), Guid.NewGuid().ToString("N"));
            var prepared = staging + ".pdf";
            var signed = staging + ".signed.pdf";
            var input = pdfFile;
            try
            {
                if (profile.BackgroundPage.Enabled || profile.PdfSettings.Security.Enabled)
                {
                    PreparePdf(input, prepared, profile, jobPasswords);
                    input = prepared;
                }

                if (profile.PdfSettings.Signature.Enabled)
                {
                    SignPdf(input, signed, profile, jobPasswords);
                    input = signed;
                }

                File.Replace(input, pdfFile, null);
            }
            finally
            {
                File.Delete(prepared);
                File.Delete(signed);
            }
        }

        public static void AddBackground(string preProcessFile, string pdfFile, ConversionProfile profile, JobPasswords jobPasswords)
        {
            if (profile.BackgroundPage.Enabled)
                PreparePdf(preProcessFile, pdfFile, profile, jobPasswords);
        }

        private static void PreparePdf(string input, string output, ConversionProfile profile, JobPasswords passwords)
        {
            var properties = new WriterProperties();
            Encrypter.SetEncryption(properties, profile, passwords);
            using (var reader = new PdfReader(input))
            using (var writer = new PdfWriter(output, properties))
            using (var document = new PdfDocument(reader, writer))
            {
                if (profile.BackgroundPage.Enabled)
                    BackgroundAdder.AddBackground(document, profile);
                if (profile.PdfSettings.Signature.Enabled)
                    SetStartPage(document, profile);
            }
        }

        private static void SetStartPage(PdfDocument pdfDocument, ConversionProfile profile)
        {
            var pageIndex = profile.PdfSettings.ViewerStartsOnPage;
            // index gets limited to at least 1 and the number of documents
            pageIndex = Math.Max(1, Math.Min(pageIndex, pdfDocument.GetNumberOfPages()));

            var navigationPage = pdfDocument.GetPage(pageIndex);
            pdfDocument.GetCatalog().SetOpenAction(PdfExplicitDestination.CreateXYZ(navigationPage, 0, 0, 1));
        }

        private static void SignPdf(string input, string output, ConversionProfile profile, JobPasswords passwords)
        {
            var properties = new ReaderProperties();
            if (profile.PdfSettings.Security.Enabled)
                properties.SetPassword(Encoding.Default.GetBytes(passwords.PdfOwnerPassword));

            try
            {
                Retry.Do(() =>
                {
                    using (var reader = new PdfReader(input, properties))
                    using (var stream = File.Create(output))
                    {
                        var signer = new PdfSigner(reader, stream, new StampingProperties().PreserveEncryption().UseAppendMode());
                        using (signer.GetDocument())
                            new Signer().SignPdfFile(signer, profile, passwords);
                    }
                }, retryInterval: TimeSpan.FromMilliseconds(300), retryCount: 5,
                    retryCondition: ex => (ex as ProcessingException)?.ErrorCode == 1);
            }
            catch (AggregateException ex)
            {
                throw ex.InnerExceptions.First();
            }
        }
    }
}
