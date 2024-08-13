using AxenitaDiabetes_HKL.ViewModel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassCreateExcelDiabetes
    
    
    {
        static public List<string> GetAllCenters()
        {
            var standorteDetails = DatabaseImport.DatabaseImport.GetHandle().t100Standort.Select(s => s.StandortName).ToList();
            return standorteDetails; //Lesevorgang der Datenbank - dh. ist hier return erforderlich
        }
        static public void GetDataCreateExcel(string standort, int currentYear)
        {
            try
            {
                string startupPath = Environment.CurrentDirectory;  //Folder CurrentDirectory - dort läuft das ProgrammsaveActiveWorkbookAsAndClose
                string filePath = startupPath + "//Excel//DiabetesDatenStandort2021.xlsm";
                ClassExcel.startExcelSession();
                ClassExcel.openWorkbook(filePath);

                var standortDetail = DatabaseImport.DatabaseImport.GetHandle().t100Standort.First(d => d.StandortName == standort);
                var guid = standortDetail.Source_instance_id ?? Guid.Empty; //Guid.Parse(standortDetail.Source_instance_id.ToString()); //Parse - convert Datatypes into another types
                var databaseType = "";
                if (standortDetail.TargetDatabase.EndsWith("R16"))
                {
                    databaseType = "R16";
                }
               else if (standortDetail.TargetDatabase.EndsWith("R18"))
                {
                    databaseType = "R18";
                }
                var patienten = ClassPatienten.GetPatientenDiabetes(standort, databaseType, guid, currentYear);

                {
                    ClassMesswerte.GetSetMesswerteLetzten2Jahre(databaseType, currentYear, patienten, guid);
                    ClassMesswerte.GetSetMesswerteLetztesJahr(databaseType, currentYear, patienten, guid);
                    //ClassDiverseWerte.GetSetLetzteBehandlung(databaseType, currentYear, patienten, guid);
                    ClassDiverseWerte.GetSetHausarzt(databaseType, currentYear, patienten, guid);
                    ClassDiverseWerte.GetSetKrankenkasse(databaseType, currentYear, patienten, guid);
                    ClassDiverseWerte.GetSetArztKontrollen(databaseType, currentYear, patienten, guid);
                    ClassMedis.GetSetMedis(databaseType, currentYear, patienten, guid);
                }

                ClassExcel.saveActiveWorkbookAsAndClose("DiabetesDaten" + standort + currentYear + ".xlsm");  // kommt in den Doku Ordner
                ClassExcel.closeExcelSession();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                MessageBox.Show(ex.StackTrace);
                if (ex.InnerException != null)
                {
                    MessageBox.Show(ex.InnerException.Message);
                }
            }
        }
    }
}
