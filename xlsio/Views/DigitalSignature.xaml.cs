using Microsoft.Win32;
using Syncfusion.Office;
using Syncfusion.XlsIO;
using InvoiceColor = System.Drawing.Color;
using System;
using System.IO;
using System.Windows;
using syncfusion.demoscommon.wpf;

namespace syncfusion.xlsiodemos.wpf
{
    public partial class DigitalSignature : DemoControl
    {
        private const string DEFAULTPATH = @"Assets\XlsIO\{0}";
        private string documentPath = string.Empty;
        private string certificatePath = string.Empty;

        public DigitalSignature()
        {
            InitializeComponent();
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
        }

        private void btnBrowseDocument_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog();
            dialog.Filter = "Excel Workbooks (*.xlsx)|*.xlsx";

            if (dialog.ShowDialog() == true)
            {
                documentPath = dialog.FileName;
                txtDocument.Text = Path.GetFileName(documentPath);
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
                using (ExcelEngine excelEngine = new ExcelEngine())
                {
                    IApplication application = excelEngine.Excel;
                    application.DefaultVersion = ExcelVersion.Xlsx;

                    IWorkbook workbook = application.Workbooks.Create(1);
                    IWorksheet worksheet = workbook.Worksheets[0];
                    worksheet.Name = "Invoice";
                    worksheet.IsGridLinesVisible = false;
                    InvoiceColor accent = InvoiceColor.FromArgb(31, 78, 121);
                    InvoiceColor light = InvoiceColor.FromArgb(221, 235, 247);
                    InvoiceColor text = InvoiceColor.FromArgb(64, 64, 64);

                    worksheet.Range["A:A"].ColumnWidth = 6;
                    worksheet.Range["B:B"].ColumnWidth = 34;
                    worksheet.Range["C:C"].ColumnWidth = 10;
                    worksheet.Range["D:D"].ColumnWidth = 14;
                    worksheet.Range["E:E"].ColumnWidth = 16;
                    worksheet.Range["A1:E40"].CellStyle.Font.FontName = "Calibri";
                    worksheet.Range["A1:E40"].CellStyle.Font.RGBColor = text;

                    // Banner
                    worksheet.Range["A1:E1"].Merge();
                    worksheet.Range["A1"].Text = "INVOICE";
                    worksheet.Range["A1:E1"].CellStyle.Color = accent;
                    worksheet.Range["A1"].CellStyle.Font.Bold = true;
                    worksheet.Range["A1"].CellStyle.Font.Size = 26;
                    worksheet.Range["A1"].CellStyle.Font.RGBColor = InvoiceColor.White;
                    worksheet.Range["A1"].CellStyle.HorizontalAlignment = ExcelHAlign.HAlignCenter;
                    worksheet.Range["A1"].CellStyle.VerticalAlignment = ExcelVAlign.VAlignCenter;
                    worksheet.SetRowHeight(1, 42);

                    // Company and invoice details
                    worksheet.Range["A3"].Text = "Adventure Works Cycles";
                    worksheet.Range["A3"].CellStyle.Font.Bold = true;
                    worksheet.Range["A3"].CellStyle.Font.Size = 14;
                    worksheet.Range["A4"].Text = "123 Market Street, Seattle, WA 98101";
                    worksheet.Range["A5"].Text = "billing@adventure-works.com";
                    worksheet.Range["D3"].Text = "Invoice No:";
                    worksheet.Range["E3"].Text = "INV-2025-0042";
                    worksheet.Range["D4"].Text = "Date:";
                    worksheet.Range["E4"].DateTime = new DateTime(2025, 6, 15);
                    worksheet.Range["E4"].NumberFormat = "mmm dd, yyyy";
                    worksheet.Range["D5"].Text = "Due Date:";
                    worksheet.Range["E5"].DateTime = new DateTime(2025, 7, 15);
                    worksheet.Range["E5"].NumberFormat = "mmm dd, yyyy";
                    worksheet.Range["D3:D5"].CellStyle.Font.Bold = true;
                    worksheet.Range["E3:E5"].HorizontalAlignment = ExcelHAlign.HAlignRight;

                    // Bill to
                    worksheet.Range["A7:E7"].Merge();
                    worksheet.Range["A7"].Text = "BILL TO";
                    worksheet.Range["A7:E7"].CellStyle.Color = light;
                    worksheet.Range["A7"].CellStyle.Font.Bold = true;
                    worksheet.Range["A7"].CellStyle.Font.RGBColor = accent;
                    worksheet.Range["A8"].Text = "Contoso Ltd.";
                    worksheet.Range["A8"].CellStyle.Font.Bold = true;
                    worksheet.Range["A9"].Text = "45 Park Avenue, New York, NY 10016";
                    worksheet.Range["A10"].Text = "accounts@contoso.com";

                    // Items table
                    string[] headers = { "#", "Description", "Qty", "Unit Price", "Amount" };
                    for (int i = 0; i < headers.Length; i++)
                        worksheet.Range[12, i + 1].Text = headers[i];
                    IRange header = worksheet.Range["A12:E12"];
                    header.CellStyle.Color = accent;
                    header.CellStyle.Font.Bold = true;
                    header.CellStyle.Font.RGBColor = InvoiceColor.White;
                    header.CellStyle.HorizontalAlignment = ExcelHAlign.HAlignCenter;
                    worksheet.SetRowHeight(12, 24);

                    object[,] items =
                    {
                        { "Mountain Bike MB-200", 2, 850.00 },
                        { "Road Helmet (Large)", 4, 59.99 },
                        { "Cycling Gloves", 4, 24.50 },
                        { "Water Bottle Set", 6, 12.75 },
                        { "Annual Maintenance Service", 1, 180.00 }
                    };
                    int row = 13;
                    for (int i = 0; i < items.GetLength(0); i++, row++)
                    {
                        worksheet.Range[row, 1].Number = i + 1;
                        worksheet.Range[row, 2].Text = (string)items[i, 0];
                        worksheet.Range[row, 3].Number = (int)items[i, 1];
                        worksheet.Range[row, 4].Number = (double)items[i, 2];
                        worksheet.Range[row, 5].Formula = $"C{row}*D{row}";
                        IRange itemRow = worksheet.Range[$"A{row}:E{row}"];
                        if (i % 2 == 1)
                            itemRow.CellStyle.Color = InvoiceColor.FromArgb(245, 248, 252);
                        itemRow.Borders[ExcelBordersIndex.EdgeBottom].LineStyle = ExcelLineStyle.Hair;
                        itemRow.Borders[ExcelBordersIndex.EdgeBottom].Color = ExcelKnownColors.Grey_25_percent;
                    }
                    int last = row - 1;
                    worksheet.Range[$"A13:A{last}"].HorizontalAlignment = ExcelHAlign.HAlignCenter;
                    worksheet.Range[$"C13:C{last}"].HorizontalAlignment = ExcelHAlign.HAlignCenter;
                    worksheet.Range[$"D13:E{last + 4}"].NumberFormat = "$#,##0.00";
                    IBorder bottom = worksheet.Range[$"A{last}:E{last}"].Borders[ExcelBordersIndex.EdgeBottom];
                    bottom.LineStyle = ExcelLineStyle.Thin;
                    bottom.Color = ExcelKnownColors.Grey_25_percent;

                    // Totals
                    int t = last + 2;
                    worksheet.Range[$"D{t}"].Text = "Subtotal";
                    worksheet.Range[$"E{t}"].Formula = $"SUM(E13:E{last})";
                    worksheet.Range[$"D{t + 1}"].Text = "Tax (8%)";
                    worksheet.Range[$"E{t + 1}"].Formula = $"E{t}*0.08";
                    worksheet.Range[$"D{t + 2}"].Text = "Total Due";
                    worksheet.Range[$"E{t + 2}"].Formula = $"E{t}+E{t + 1}";
                    IRange total = worksheet.Range[$"A{t + 2}:E{t + 2}"];
                    total.CellStyle.Color = light;
                    total.CellStyle.Font.Bold = true;
                    total.CellStyle.Font.Size = 13;
                    total.CellStyle.Font.RGBColor = accent;
                    worksheet.Range[$"D{t}:D{t + 2}"].HorizontalAlignment = ExcelHAlign.HAlignRight;

                    // Notes
                    int n = t + 4;
                    worksheet.Range[$"A{n}"].Text = "Payment Terms";
                    worksheet.Range[$"A{n}"].CellStyle.Font.Bold = true;
                    worksheet.Range[$"A{n}"].CellStyle.Font.RGBColor = accent;
                    worksheet.Range[$"A{n + 1}"].Text = "Payment is due within 30 days. Please include the invoice number with your payment.";
                    worksheet.Range[$"A{n + 3}"].Text = "Thank you for your business!";
                    worksheet.Range[$"A{n + 3}"].CellStyle.Font.Bold = true;
                    worksheet.Range[$"A{n + 3}"].CellStyle.Font.Italic = true;

                    worksheet.UsedRange.AutofitRows();
                    worksheet.SetRowHeight(1, 42);
                    worksheet.PageSetup.FitToPagesWide = 1;
                    worksheet.PageSetup.FitToPagesTall = 1;

                    worksheet.EnableSheetCalculations();
                    worksheet.Calculate();

                    SaveSigned(workbook, GetFullTemplatePath("Certificate.pfx"), "password123", "DigitalSignature.xlsx");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void btnSign_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(documentPath) || string.IsNullOrEmpty(certificatePath))
            {
                MessageBox.Show("Please choose an Excel workbook and a certificate.",
                    "Input Required", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                using (ExcelEngine excelEngine = new ExcelEngine())
                {
                    IApplication application = excelEngine.Excel;
                    application.DefaultVersion = ExcelVersion.Xlsx;

                    IWorkbook workbook = application.Workbooks.Open(documentPath);
                    SaveSigned(workbook, certificatePath, passwordBox.Password, "SignedWorkbook.xlsx");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private string GetFullTemplatePath(string fileName)
        {
            return string.Format(DEFAULTPATH, fileName);
        }

        private void SaveSigned(IWorkbook workbook, string certificateFile, string password, string outputFile)
        {
            OfficeDigitalSignatureCertificate certificate =
                new OfficeDigitalSignatureCertificate(certificateFile, password);

            SignatureSettings settings = new SignatureSettings
            {
                XmlDsigLevel = radioXmlDsig.IsChecked == true
                    ? XmlDsigLevel.XmlDSig
                    : XmlDsigLevel.XAdEsEpes
            };

            if (!string.IsNullOrEmpty(txtComment.Text))
                settings.Comments = txtComment.Text;

            workbook.AddDigitalSignature(certificate, settings);
            workbook.SaveAs(outputFile);
            workbook.Close();

            if (MessageBox.Show("Do you want to view the signed Excel workbook?", "Workbook Signed",
                MessageBoxButton.YesNo, MessageBoxImage.Information) == MessageBoxResult.Yes)
            {
                System.Diagnostics.Process.Start(
                    new System.Diagnostics.ProcessStartInfo(outputFile) { UseShellExecute = true });
            }
        }
    }
}
