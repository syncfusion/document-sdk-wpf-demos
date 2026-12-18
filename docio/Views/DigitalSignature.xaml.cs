using Microsoft.Win32;
using syncfusion.dociodemos.wpf;
using Syncfusion.DocIO.DLS;
using Syncfusion.Office;
using System;
using System.IO;
using System.Windows;
using syncfusion.demoscommon.wpf;
using Syncfusion.DocIO;
using Syncfusion.DocToPDFConverter;

namespace syncfusion.dociodemos.wpf
{
    public partial class DigitalSignature : DemoControl
    {
        private string documentPath = string.Empty;
        private string imagePath = string.Empty;
        private string certificatePath = string.Empty;

        public DigitalSignature()
        {
            InitializeComponent();
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
        }

        private void SignatureType_Changed(object sender, RoutedEventArgs e)
        {
            //The controls are not yet created when the default option is checked during initialization.
            if (radioInvisible == null || radioGeneratePdf == null || radioExistingPdf == null)
                return;

            //PDF output is supported only for visible signatures.
            bool isInvisible = radioInvisible.IsChecked == true;
            Visibility pdfVisibility = isInvisible ? Visibility.Collapsed : Visibility.Visible;
            radioGeneratePdf.Visibility = pdfVisibility;
            radioExistingPdf.Visibility = pdfVisibility;

            if (isInvisible)
            {
                radioGenerateDocx.IsChecked = true;
                radioExistingDocx.IsChecked = true;
            }
        }

        private void btnBrowseDocument_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog();

            dialog.Filter =
                "Word Documents (*.docx)|*.docx|Word Documents (*.doc)|*.doc";

            if (dialog.ShowDialog() == true)
            {
                documentPath = dialog.FileName;
                txtDocument.Text = Path.GetFileName(documentPath);
            }
        }

        private void btnBrowseImage_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog();

            dialog.Filter =
                "Image Files (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg";

            if (dialog.ShowDialog() == true)
            {
                imagePath = dialog.FileName;
                txtImage.Text = Path.GetFileName(imagePath);
            }
        }

        private void btnBrowseCertificate_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog();

            dialog.Filter = "Certificate (*.pfx)|*.pfx";

            if (dialog.ShowDialog() == true)
            {
                certificatePath = dialog.FileName;
                txtCertificate.Text = Path.GetFileName(certificatePath);
            }
        }

        private void btnCreate_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                using (WordDocument document = new WordDocument())
                {
                    IWSection section = document.AddSection();
                    WTextBody body = section.Body;
                    IWTextRange textRange = body.AddParagraph().AppendText("INVOICE");
                    textRange.CharacterFormat.Bold = true;
                    textRange.CharacterFormat.FontSize = 24;
                    body.AddParagraph();
                    textRange = body.AddParagraph().AppendText("This invoice has been generated for the goods and services provided as per our agreement.\r\nWe value your business and look forward to serving you again in the future.");
                    body.AddParagraph();

                    OfficeDigitalSignatureCertificate certificate =
                        new OfficeDigitalSignatureCertificate(
                            @"Assets\DocIO\Certificate.pfx",
                            "password123");

                    SignatureSettings settings = new SignatureSettings
                    {
                        SignTime = DateTime.Now,
                        Comments = txtComment.Text
                    };

                    if (radioXmlDsig.IsChecked == true)
                        settings.XmlDsigLevel = XmlDsigLevel.XmlDSig;
                    else
                        settings.XmlDsigLevel = XmlDsigLevel.XAdEsEpes;

                    if (radioVisible.IsChecked == true)
                    {
                        SignatureLineSettings signatureLine =
                            new SignatureLineSettings()
                            {
                                Signer = "John Doe",
                                SignerTitle = "Manager",
                                Email = "john.doe@company.com",
                                ShowDate = true
                            };

                        WPicture picture =
                            section.AddParagraph()
                                   .AppendSignatureLine(signatureLine, 192, 96)
                            as WPicture;

                        settings.SignatureLineId =
                            picture.SignatureLine.Id;

                        settings.SignatureLineImage =
                            File.ReadAllBytes(@"Assets\DocIO\Signature.png");
                    }

                    document.AddDigitalSignature(
                        certificate,
                        settings);
                    bool isValid = document.DigitalSignatures.IsValid;

                    SaveAndView(document, "DigitalSignature.docx", radioGeneratePdf.IsChecked == true, "Do you want to view the generated Word document?");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }
        private void btnSign_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(documentPath))
                {
                    MessageBox.Show(
                        "Please choose a Word document.",
                        "Document Required",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                if (string.IsNullOrEmpty(certificatePath))
                {
                    MessageBox.Show(
                        "Please choose a certificate.",
                        "Certificate Required",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                if (radioVisible.IsChecked == true && string.IsNullOrEmpty(imagePath))
                {
                    MessageBox.Show(
                        "Please choose a signature image.",
                        "Image Required",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                if (string.IsNullOrEmpty(passwordBox.Password))
                {
                    MessageBox.Show(
                        "Please enter the certificate password.",
                        "Password Required",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                    return;
                }

                using (WordDocument document =
                    new WordDocument(documentPath, FormatType.Automatic))
                {
                    OfficeDigitalSignatureCertificate certificate =
                        new OfficeDigitalSignatureCertificate(
                            certificatePath,
                            passwordBox.Password);

                    SignatureSettings settings =
                        new SignatureSettings
                        {
                            SignTime = DateTime.Now,
                            Comments = txtComment.Text
                        };

                    if (radioXmlDsig.IsChecked == true)
                        settings.XmlDsigLevel = XmlDsigLevel.XmlDSig;
                    else
                        settings.XmlDsigLevel = XmlDsigLevel.XAdEsEpes;

                    if(radioVisible.IsChecked == true)
                    {
                        AddSignatureLine(document);
                        WPicture picture = GetSignatureLine(document);

                        if (picture != null)
                        {
                            settings.SignatureLineId =
                                picture.SignatureLine.Id;

                            if (!string.IsNullOrEmpty(imagePath) &&
                                File.Exists(imagePath))
                            {
                                settings.SignatureLineImage =
                                    File.ReadAllBytes(imagePath);
                            }
                        }
                    }

                    document.AddDigitalSignature(
                        certificate,
                        settings);

                    SaveAndView(document, "SignedWordDocument.docx", radioExistingPdf.IsChecked == true, "Do you want to view the signed Word document?");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    ex.Message,
                    "Error",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
        }

        private void SaveAndView(WordDocument document, string docxFile, bool saveAsPdf, string viewPrompt)
        {
            string outputFile = docxFile;

            if (saveAsPdf)
            {
                outputFile = Path.ChangeExtension(docxFile, ".pdf");

                //Save the signed document as DOCX, open it again and convert it to PDF.
                //The PDF shows the signature line but does not carry the Word digital signature.
                using (MemoryStream stream = new MemoryStream())
                {
                    document.Save(stream, FormatType.Docx);
                    stream.Position = 0;

                    using (WordDocument signedDocument = new WordDocument(stream, FormatType.Docx))
                    using (DocToPDFConverter converter = new DocToPDFConverter())
                    using (Syncfusion.Pdf.PdfDocument pdfDocument = converter.ConvertToPDF(signedDocument))
                    {
                        pdfDocument.Save(outputFile);
                    }
                }
            }
            else
            {
                document.Save(outputFile, FormatType.Docx);
            }

            if (MessageBox.Show(
                saveAsPdf ? "Do you want to view the generated PDF document?" : viewPrompt,
                "Document Created",
                MessageBoxButton.YesNo,
                MessageBoxImage.Information)
                == MessageBoxResult.Yes)
            {
                System.Diagnostics.Process process =
                    new System.Diagnostics.Process();

                process.StartInfo =
                    new System.Diagnostics.ProcessStartInfo(outputFile)
                    {
                        UseShellExecute = true
                    };

                process.Start();
            }
        }
        private void AddSignatureLine(WordDocument document)
        {
            SignatureLineSettings settings = new SignatureLineSettings
            {
                Signer = "John Doe",
                SignerTitle = "Manager",
                Email = "john.doe@company.com",
                ShowDate = true
            };

            document.LastSection
                    .AddParagraph()
                    .AppendSignatureLine(settings, 192, 96);
        }
        private WPicture GetSignatureLine(WordDocument document)
        {
            foreach (WSection section in document.Sections)
            {
                foreach (WParagraph paragraph in section.Paragraphs)
                {
                    foreach (Entity entity in paragraph.ChildEntities)
                    {
                        if (entity is WPicture picture &&
                            picture.IsSignatureLine)
                        {
                            return picture;
                        }
                    }
                }
            }

            return null;
        }
    }
}
