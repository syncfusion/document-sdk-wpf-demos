#region Copyright Syncfusion Inc. 2001 - 2017
//
//  Copyright Syncfusion Inc. 2001 - 2017. All rights reserved.
//
//  Use of this code is subject to the terms of our license.
//  A copy of the current license can be obtained at any time by e-mailing
//  licensing@syncfusion.com. Any infringement will be prosecuted under
//  applicable laws. 
//
#endregion
using System;
using System.Windows;
using System.IO;
using Microsoft.Win32;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIO;
using syncfusion.demoscommon.wpf;

namespace syncfusion.dociodemos.wpf
{
    /// <summary>
    /// Interaction logic for Window1.xaml
    /// </summary>
    public partial class WordToEPUB : DemoControl
    {
        #region Fields
        private string fullPath;
        OpenFileDialog openFileDialog1 = new OpenFileDialog();
        #endregion

        #region Dispose
        protected override void Dispose(bool disposing)
        {            
            //Release all resources
            base.Dispose(disposing);
        }
        #endregion

        #region Constructor
        public WordToEPUB()
        {
            InitializeComponent();
            fullPath = string.Empty;
            openFileDialog1.InitialDirectory = new DirectoryInfo(@"Assets\DocIO\").FullName;
            openFileDialog1.Filter = "Word Document(*.doc *.docx *.rtf *.dot *.dotm *.dotx *.docm *.xml *.txt)|*.doc;*.docx;*.rtf;*.dot;*.dotm;*.dotx;*.docm;*.xml;*.txt";
            this.textBox1.IsReadOnly = true;
        }
        #endregion

        #region Events
        private void btnToEPub_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(fullPath))
            {
                MessageBox.Show("Browse a Word document and then click the button to convert as an EPUB document", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
            string extension = Path.GetExtension(fullPath).ToLowerInvariant();
            if (extension != ".doc" && extension != ".docx" && extension != ".rtf" && extension != ".docm" &&
                extension != ".dotx" && extension != ".dotm" && extension != ".dot" && extension != ".xml" && extension != ".txt")
            {
                MessageBox.Show("Please choose Word format document to convert to EPUB", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
            if (File.Exists(fullPath))
            {
                string outputFileName = Path.GetFileNameWithoutExtension(fullPath) + ".epub";
                try
                {
                    using (WordDocument document = new WordDocument(fullPath, FormatType.Automatic))
                    {
                        document.SaveOptions.EPubExportFont = this.chkBox1.IsChecked.Value;
                        document.Save(outputFileName, FormatType.EPub);
                    }

                    //Message box confirmation to view the created document.
                    if (MessageBox.Show("Conversion Successful. Do you want to view the EPUB File?", "Status", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                    {
                        try
                        {
                            System.Diagnostics.Process process = new System.Diagnostics.Process();
                            process.StartInfo = new System.Diagnostics.ProcessStartInfo(outputFileName) { UseShellExecute = true };
                            process.Start();
                        }
                        catch (System.ComponentModel.Win32Exception)
                        {
                            MessageBox.Show("EPUB viewer is not installed in this system!", "Status");
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show(ex.ToString(), "Error", MessageBoxButton.OK, MessageBoxImage.Stop);
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (ex is IOException)
                        MessageBox.Show("Please close the file (" + Directory.GetCurrentDirectory() + "\\" + outputFileName + ") then try generating the document.", "File is already open",
                             MessageBoxButton.OK, MessageBoxImage.Error);
                    else
                        MessageBox.Show("Document could not be generated, Could you please email the error details with along input document to support@syncfusion.com for trouble shooting" + "\r\n" + ex.ToString(), "Error",
                                MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
            else
            {
                MessageBox.Show("File doesn’t exist");
            }
        }

        private void btnBrowse_Click(object sender, RoutedEventArgs e)
        {
            openFileDialog1.FileName = "";

            if (openFileDialog1.ShowDialog().Value)
            {
                this.textBox1.Text = openFileDialog1.SafeFileName;
                fullPath = openFileDialog1.FileName;
            }
        }
        #endregion
    }
}