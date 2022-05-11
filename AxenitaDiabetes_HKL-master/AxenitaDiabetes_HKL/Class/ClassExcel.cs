using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassExcel
    {
        private static Workbook actualBook;
        private static Application app;
        public static string namesWithinWorkbook;
        public static void startExcelSession()
        {
            app = new Application();  //Excel Applikation 
            app.ScreenUpdating = false;  //BIldschirmwechsel/Blinken abschalten
        }
        public static void closeExcelSession()
        {
            app.ScreenUpdating = true;
            app.Quit();  //Excelblätter schliessen durch Quit weil sonst zuviele offen bleiben und Performance fressen
        }
        public static void openWorkbook(string path)
        {
            actualBook = app.Workbooks.Open(path);
            app.Calculation = XlCalculation.xlCalculationManual;
            // test
            // get Named Range
            try
            {
                Worksheet actSheet = actualBook.Sheets["1. Datenerfassung"];
                Names wbNames = actualBook.Names;
                namesWithinWorkbook = "";
                foreach (Name n in wbNames)
                {
                    var xx = n.Name;
                    namesWithinWorkbook = namesWithinWorkbook + xx + ",";
                    //System.Windows.Forms.MessageBox.Show(n.Name);
                }
            }
            catch (Exception)
            {
                //throw;
            }
        }
        public static void saveActiveWorkbookAsAndClose(string newName)
        {
            if (actualBook != null)
            {
                app.Calculation = XlCalculation.xlCalculationAutomatic;
                actualBook.Close(true,newName);
            }
        }
        public static void saveCloseActiveWorkbook()
        {
            if (actualBook != null)
            {
                app.Calculation = XlCalculation.xlCalculationAutomatic;
                actualBook.Close(true);
            }
        }


        public static List<int> getPatientNumberList(string sheetName, string colHeader)
        {
            var patientNumber = new List<int>();
            var curCol = actualBook.Names.Item(colHeader).RefersToRange.Column;
            var firstPatientRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            var patientenNr = actualBook.Sheets[sheetName].Range("A" + firstPatientRow + ":A10000").Value;
            try
            {
                for (int i = 0; i < 9993; i++)
                {
                    if (patientenNr[i+1, curCol] == null)
                    {
                        break;
                    }
                    else
                    {
                        patientNumber.Add(Convert.ToInt32(patientenNr[i+1, 1]));
                    }
                }
            }
            catch (Exception )
            {
                System.Windows.MessageBox.Show("Error getPatientNumberList");
            }
            return patientNumber;
        }
        public static void setValueYesNo(string sheetName, int row, string colRange, string value)
        {
            Worksheet actSheet = actualBook.Sheets[sheetName];
            var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
            var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            if (value=="1") { actSheet.Cells[row + curRow, curCol] = "Ja"; }
            if (value=="0") { actSheet.Cells[row + curRow, curCol] = "Nein"; }
        }
        public static void setDefaultNo(int row, string colRange)
        {
            Worksheet actSheet = actualBook.Sheets[2];
            var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
            var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            actSheet.Cells[row + curRow, curCol] = "Nein"; 
        }
        public static void setYes(string sheetName, int row, string colRange)
        {
            Worksheet actSheet = actualBook.Sheets[sheetName];
            var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
            var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            actSheet.Cells[row + curRow, curCol] = "Ja";
        }
        public static void setNo(string sheetName, int row, string colRange)
        {
            Worksheet actSheet = actualBook.Sheets[sheetName];
            var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
            var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            actSheet.Cells[row + curRow, curCol] = "Nein";
        }
        public static void setValuePlusOne(string sheetName, int row, string fieldRange)
        {
            try
            {
                Worksheet actSheet = actualBook.Sheets[sheetName];
                var curCol = actualBook.Names.Item(fieldRange).RefersToRange.Column;
                var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
                int currentValue;
                if (!int.TryParse(actSheet.Cells[curRow + row, curCol].Value, out currentValue) )
                    {
                    currentValue = 0;
                }
               // var current = ClassUtil.getNumber(actSheet.Cells[curRow + row, curCol].Value);
                actSheet.Cells[curRow + row, curCol] = currentValue + 1;
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message);
            }
        }
        public static void setValueDate(int row,string colRange, DateTime? value)
        {
            Worksheet actSheet = actualBook.Sheets[2];
            var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
            var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
            actSheet.Cells[row + curRow, curCol] = value;
        }
        public static void setValueDate2(string sheetName, int row, string fieldRange, DateTime? value)
        {
            try
            {
                Worksheet actSheet = actualBook.Sheets[sheetName];
                var curCol = actualBook.Names.Item(fieldRange).RefersToRange.Column;
                var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
                actSheet.Cells[curRow + row, curCol] = value;
            }
            catch (Exception )
            {

                //throw;
            }
        }
        public static void setValue2(string sheetName, int row, string fieldRange, string value)
        {
            try
            {
                Worksheet actSheet = actualBook.Sheets[sheetName];
                var curCol = actualBook.Names.Item(fieldRange).RefersToRange.Column;
                var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
                actSheet.Cells[curRow + row, curCol] = value;
            }
            catch (Exception )
            {
                //toDo: hier noch die Alternative einsetzen, zb Fehlerlog --dh. müsste ein Logbuch erstellt werden
                //throw; 
            }
        }
        public static void setValue3(string sheetName, int row, string fieldRange, string value)
        {
            try
            {
                Worksheet actSheet = actualBook.Sheets[sheetName];
                var curCol = actualBook.Names.Item(fieldRange).RefersToRange.Column;
                var curRow = actualBook.Names.Item(fieldRange).RefersToRange.Row;
                actSheet.Cells[curRow + row, curCol] = value;
            }
            catch (Exception )
            {
                //toDo: hier noch die Alternative einsetzen, zb Fehlerlog --dh. müsste ein Logbuch erstellt werden

                //throw;
            }
        }
        public static void setValue(string sheetName, int row,string colRange, string value)
        {
            try
            {
                Worksheet actSheet = actualBook.Sheets[sheetName];
                var curCol = actualBook.Names.Item(colRange).RefersToRange.Column;
                var curRow = actualBook.Names.Item("firstPatientRow").RefersToRange.Row;
                actSheet.Cells[row + curRow, curCol] = value;
            }
            catch (Exception )
            {
                //toDo: hier noch die Alternative einsetzen, zb Fehlerlog --dh. müsste ein Logbuch erstellt werden

                //throw;
            }
        }
        private static void moveValue(Workbook book, string namedRange, string value)
        {
            try
            {
                book.Names.Item(namedRange).RefersToRange.Value = value;
            }
            catch (System.Exception )
            {
                //toDo: hier noch die Alternative einsetzen, zb Fehlerlog --dh. müsste ein Logbuch erstellt werden


            }
        }
    }
}
