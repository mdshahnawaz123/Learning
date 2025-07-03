using Autodesk.Revit.DB;
using Autodesk.Revit.UI;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using Excel = Microsoft.Office.Interop.Excel;

namespace Learning
{
    public partial class ClashUI : Window
    {
        private Document doc;
        private UIDocument uidoc;

        public ClashUI(Document doc, UIDocument uidoc)
        {
            InitializeComponent();
            this.doc = doc;
            this.uidoc = uidoc;
        }

        private void ImportExcelButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var importFile = new OpenFileDialog
                {
                    Filter = "Excel Files|*.xlsx;*.xls"
                };

                if (importFile.ShowDialog() == true)
                {
                    Excel.Application excelApp = new Excel.Application();
                    Excel.Workbook workbook = excelApp.Workbooks.Open(importFile.FileName);
                    Excel._Worksheet worksheet = workbook.Sheets[1];
                    Excel.Range range = worksheet.UsedRange;

                    List<Clashitem> clashItems = new List<Clashitem>();
                    int rowCount = range.Rows.Count;

                    for (int row = 2; row <= rowCount; row++) // Assuming row 1 is header
                    {
                        string elementId = Convert.ToString((range.Cells[row, 1] as Excel.Range)?.Value2);
                        string clashName = Convert.ToString((range.Cells[row, 2] as Excel.Range)?.Value2);
                        string clashLocation = Convert.ToString((range.Cells[row, 3] as Excel.Range)?.Value2);
                        string status = Convert.ToString((range.Cells[row, 4] as Excel.Range)?.Value2);

                        clashItems.Add(new Clashitem
                        {
                            ElementId = elementId,
                            ClashName = clashName,
                            ClashLocation = clashLocation,
                            Status = status
                        });
                    }

                    workbook.Close(false);
                    excelApp.Quit();

                    // Clean up COM objects
                    Marshal.ReleaseComObject(range);
                    Marshal.ReleaseComObject(worksheet);
                    Marshal.ReleaseComObject(workbook);
                    Marshal.ReleaseComObject(excelApp);

                    ClashListView.ItemsSource = clashItems;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error importing Excel: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        public class Clashitem
        {
            public string ElementId { get; set; }
            public string ClashName { get; set; }
            public string ClashLocation { get; set; }
            public string Status { get; set; }
        }
        private void ClashListView_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (ClashListView.SelectedItem is Clashitem selectedClash)
            {
                try
                {
                    if (int.TryParse(selectedClash.ElementId, out int elementIdInt))
                    {
                        ElementId elemId = new ElementId(elementIdInt);
                        Element element = doc.GetElement(elemId);

                        if (element != null)
                        {
                            uidoc.ShowElements(elemId); // Zoom to element
                            uidoc.Selection.SetElementIds(new List<ElementId> { elemId }); // Highlight in Revit
                        }
                        else
                        {
                            MessageBox.Show($"Element with ID {elementIdInt} not found.", "Not Found", MessageBoxButton.OK, MessageBoxImage.Warning);
                        }
                    }
                    else
                    {
                        MessageBox.Show($"Invalid Element ID format: {selectedClash.ElementId}", "Format Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error selecting element: {ex.Message}", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }


    }
}
