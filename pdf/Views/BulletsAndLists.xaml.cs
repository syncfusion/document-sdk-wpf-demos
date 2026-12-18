#region Copyright Syncfusion Inc. 2001-2020.
// Copyright Syncfusion Inc. 2001-2020. All rights reserved.
// Use of this code is subject to the terms of our license.
// A copy of the current license can be obtained at any time by e-mailing
// licensing@syncfusion.com. Any infringement will be prosecuted under
// applicable laws. 
#endregion
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Syncfusion.Pdf;
using Syncfusion.Pdf.Graphics;
using Syncfusion.Pdf.Lists;
using System.Drawing;
using Syncfusion.Windows.Shared;
using syncfusion.demoscommon.wpf;
using System.Windows.Resources;
using System.IO;

namespace syncfusion.pdfdemos.wpf
{
    /// <summary>
    /// Interaction logic for Window1.xaml
    /// </summary>
    public partial class BulletsAndLists : DemoControl
    {
        # region Constructor
        /// <summary>
        /// Window constructor
        /// </summary>
        public BulletsAndLists()
        {

            InitializeComponent();
        }
        #endregion
        #region Dispose
        protected override void Dispose(bool disposing)
        {
            //Release all resources
            base.Dispose(disposing);
        }
        #endregion
        # region Events
        /// <summary>
        /// Creates PDF
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Button_Click(object sender, RoutedEventArgs e)
        {
            //Create a new PDF document with a 40pt margin on all sides
            PdfDocument document = new PdfDocument();
            document.PageSettings.Margins.All = 40;

            //Add a page
            PdfPage page = document.Pages.Add();
            PdfGraphics graphics = page.Graphics;
            float pageWidth = graphics.ClientSize.Width;
            float pageHeight = graphics.ClientSize.Height;
            float contentWidth = pageWidth - 70;

            //Fonts
            PdfFont titleFont = new PdfStandardFont(PdfFontFamily.Helvetica, 20, PdfFontStyle.Bold);
            PdfFont subtitleFont = new PdfStandardFont(PdfFontFamily.Helvetica, 10, PdfFontStyle.Regular);
            PdfFont sectionFont = new PdfStandardFont(PdfFontFamily.Helvetica, 12, PdfFontStyle.Bold);
            PdfFont listFont = new PdfStandardFont(PdfFontFamily.Helvetica, 10, PdfFontStyle.Regular);
            PdfFont nestedListFont = new PdfStandardFont(PdfFontFamily.Helvetica, 9, PdfFontStyle.Italic);
            PdfFont badgeFont = new PdfStandardFont(PdfFontFamily.Helvetica, 8, PdfFontStyle.Bold);
            PdfFont footerFont = new PdfStandardFont(PdfFontFamily.Helvetica, 8, PdfFontStyle.Italic);

            //Brushes
            PdfBrush whiteBrush = new PdfSolidBrush(new PdfColor(255, 255, 255));
            PdfBrush blackBrush = new PdfSolidBrush(new PdfColor(0, 0, 0));
            PdfBrush darkBlueBrush = new PdfSolidBrush(new PdfColor(24, 74, 124));
            PdfBrush tealBrush = new PdfSolidBrush(new PdfColor(0, 121, 107));
            PdfBrush darkGrayBrush = new PdfSolidBrush(new PdfColor(55, 55, 55));
            PdfBrush pageBackgroundBrush = new PdfSolidBrush(new PdfColor(248, 251, 250));
            PdfBrush headerBackgroundBrush = new PdfSolidBrush(new PdfColor(19, 78, 94));
            PdfBrush lightTealBrush = new PdfSolidBrush(new PdfColor(223, 242, 239));
            PdfBrush paleBlueBrush = new PdfSolidBrush(new PdfColor(230, 240, 248));
            PdfBrush footerBackgroundBrush = new PdfSolidBrush(new PdfColor(231, 243, 241));
            PdfBrush decorativeTealBrush = new PdfSolidBrush(new PdfColor(26, 148, 132));
            PdfBrush decorativeBlueBrush = new PdfSolidBrush(new PdfColor(54, 116, 166));

            //Pens
            PdfPen borderPen = new PdfPen(new PdfColor(195, 219, 216), 0.75f);
            PdfPen badgePen = new PdfPen(new PdfColor(0, 121, 107), 0.5f);

            //Brochure background and decorative elements
            graphics.DrawRectangle(pageBackgroundBrush, new RectangleF(0, 0, pageWidth, pageHeight));
            graphics.DrawRectangle(headerBackgroundBrush, new RectangleF(0, 0, pageWidth, 100));
            graphics.DrawRectangle(decorativeTealBrush, new RectangleF(0, 100, 8, pageHeight - 100));
            graphics.DrawEllipse(decorativeTealBrush, new RectangleF(pageWidth - 88, -28, 112, 112));
            graphics.DrawEllipse(decorativeBlueBrush, new RectangleF(pageWidth - 51, 48, 46, 46));
            graphics.DrawEllipse(lightTealBrush, new RectangleF(pageWidth - 112, 63, 21, 21));
            graphics.DrawRectangle(decorativeTealBrush, new RectangleF(8, 100, pageWidth - 8, 4));

            graphics.DrawString("SMART TRAVEL PLANNER", titleFont, whiteBrush, new RectangleF(28, 22, pageWidth - 155, 28));
            graphics.DrawString("Plan with confidence. Pack with purpose. Travel responsibly.", subtitleFont, lightTealBrush, new RectangleF(29, 58, pageWidth - 175, 20));

            PdfStringFormat format = new PdfStringFormat();
            format.LineSpacing = 4f;
            float sectionGap = 10;
            float sectionHeadingHeight = 24;

            //Draws a rounded section heading with a numbered badge
            Action<string, string, float, PdfBrush> drawSectionHeading = (number, title, y, background) =>
            {
                graphics.DrawPath(borderPen, background, RoundedRectangle(25, y, pageWidth - 50, sectionHeadingHeight, 5));
                graphics.DrawPath(badgePen, tealBrush, RoundedRectangle(30, y + 4, 28, 16, 4));
                graphics.DrawString(number, badgeFont, whiteBrush, new RectangleF(37, y + 7, 17, 10));
                graphics.DrawString(title, sectionFont, darkBlueBrush, new RectangleF(67, y + 5, contentWidth - 45, 16));
            };

            float currentY = 120;

            //Section 1: ordered list
            drawSectionHeading("01", "Before You Travel", currentY, paleBlueBrush);
            currentY += sectionHeadingHeight + 8;
            PdfOrderedList preparationList = new PdfOrderedList();
            preparationList.Marker.Style = PdfNumberStyle.Numeric;
            preparationList.Marker.Brush = blackBrush;
            preparationList.Brush = blackBrush;
            preparationList.Font = listFont;
            preparationList.StringFormat = format;
            preparationList.Indent = 15;
            preparationList.TextIndent = 10;
            preparationList.Items.Add("Choose the destination and confirm the travel dates.");
            preparationList.Items.Add("Prepare a realistic budget for transport, accommodation, food, and activities.");
            preparationList.Items.Add("Book transportation and accommodation in advance.");
            preparationList.Items.Add("Verify identification documents, permits, and destination requirements.");
            preparationList.Items.Add("Create a flexible itinerary and share it with a trusted contact.");
            PdfLayoutResult result = preparationList.Draw(page, new RectangleF(42, currentY, pageWidth - 72, pageHeight - currentY));
            currentY = result.Bounds.Bottom + sectionGap;

            //Section 2: nested unordered lists
            drawSectionHeading("02", "Packing Essentials", currentY, lightTealBrush);
            currentY += sectionHeadingHeight + 8;
            PdfUnorderedList packingList = new PdfUnorderedList();
            packingList.Marker.Style = PdfUnorderedMarkerStyle.Disk;
            packingList.Marker.Brush = blackBrush;
            packingList.Brush = blackBrush;
            packingList.Font = listFont;
            packingList.StringFormat = format;
            packingList.Indent = 15;
            packingList.TextIndent = 10;
            packingList.Items.Add("Travel documents");
            packingList.Items.Add("Clothing and personal items");
            packingList.Items.Add("Technology and accessories");

            string[][] packingItems =
            {
                new[] { "Passport, identification card, and required permits", "Transportation and accommodation confirmations", "Emergency contacts and travel insurance details" },
                new[] { "Weather-appropriate and comfortable clothing", "Reusable water bottle and personal care essentials", "Compact first-aid supplies and required medication" },
                new[] { "Mobile phone, charger, and portable power bank", "Universal travel adapter and charging cables", "Offline maps, digital tickets, and document backups" }
            };
            for (int i = 0; i < packingItems.Length; i++)
            {
                PdfUnorderedList subList = new PdfUnorderedList();
                subList.Marker.Style = PdfUnorderedMarkerStyle.Circle;
                subList.Marker.Brush = darkGrayBrush;
                subList.Brush = darkGrayBrush;
                subList.Font = nestedListFont;
                subList.StringFormat = format;
                subList.Indent = 22;
                subList.TextIndent = 10;
                foreach (string item in packingItems[i])
                    subList.Items.Add(item);
                packingList.Items[i].SubList = subList;
            }
            result = packingList.Draw(page, new RectangleF(42, currentY, pageWidth - 72, pageHeight - currentY));
            currentY = result.Bounds.Bottom + sectionGap;

            //Section 3: icon-based bullets with a custom image marker
            drawSectionHeading("03", "Travel Responsibly", currentY, paleBlueBrush);
            currentY += sectionHeadingHeight + 8;
            string[] responsibleTravelItems =
            {
                "Support local businesses, guides, markets, and community-based experiences.",
                "Carry reusable essentials and avoid unnecessary single-use items.",
                "Respect local customs, public spaces, wildlife, and natural environments.",
                "Use public transportation, shared mobility, or walking whenever practical."
            };
            using (Stream imageStream = GetFileStream("travel-marker.png"))
            {
                PdfImage markerImage = PdfImage.FromStream(imageStream);
                float markerSize = 16;
                float markerX = 46;
                float textX = 70;
                float itemHeight = 25;
                foreach (string item in responsibleTravelItems)
                {
                    graphics.DrawImage(markerImage, new RectangleF(markerX, currentY, markerSize, markerSize));
                    graphics.DrawString(item, listFont, blackBrush, new RectangleF(textX, currentY, pageWidth - textX - 24, itemHeight));
                    currentY += itemHeight;
                }
            }

            //Footer
            graphics.DrawRectangle(footerBackgroundBrush, new RectangleF(8, pageHeight - 42, pageWidth - 8, 42));
            graphics.DrawRectangle(decorativeTealBrush, new RectangleF(8, pageHeight - 42, pageWidth - 8, 1));
            graphics.DrawString("Good planning creates more time for meaningful experiences.", footerFont, darkBlueBrush, new RectangleF(28, pageHeight - 27, pageWidth - 90, 15));

            document.Save("BulletsAndLists.pdf");
			document.Close(true);
            //Message box confirmation to view the created PDF document.
            if (MessageBox.Show("Do you want to view the PDF file?", "PDF File Created",
                MessageBoxButton.YesNo, MessageBoxImage.Information) == MessageBoxResult.Yes)
            {
                //Launching the PDF file using the default Application.[Acrobat Reader]
                System.Diagnostics.Process process = new System.Diagnostics.Process();
                process.StartInfo = new System.Diagnostics.ProcessStartInfo("BulletsAndLists.pdf") { UseShellExecute = true };
                process.Start();
            }
        }
        private PdfPath RoundedRectangle(float x, float y, float width, float height, float radius)
        {
            float d = radius * 2;
            PdfPath path = new PdfPath();
            path.AddArc(x, y, d, d, 180, 90);
            path.AddArc(x + width - d, y, d, d, 270, 90);
            path.AddArc(x + width - d, y + height - d, d, d, 0, 90);
            path.AddArc(x, y + height - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
        private Stream GetFileStream(string fileName)
        {
            Uri uriResource = new Uri("/syncfusion.pdfdemos.wpf;component/Assets/PDF/" + fileName, UriKind.Relative);
            StreamResourceInfo streamResourceInfo = Application.GetResourceStream(uriResource);
            return streamResourceInfo.Stream;
        }
        # endregion
    }
}
