using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassCreateExcelHKL
    {
        static public void GetDataCreateExcel(string standort, int currentYear)
        {
            try
            {
                string startupPath = Environment.CurrentDirectory;
                string filePath = startupPath + "//Excel//HerzKreislaufDatenStandort2021.xlsm";
                ClassExcel.startExcelSession();
                ClassExcel.openWorkbook(filePath);

                var standortDetail = DatabaseImport.DatabaseImport.GetHandle().t100Standort.First(d => d.StandortName == standort);
                var guid = Guid.Parse(standortDetail.Source_instance_id.ToString());
                var databaseType = "";
                if (standortDetail.TargetDatabase.EndsWith("R18"))  //auf R18 umgeschrieben
                {
                    databaseType = "R18";   //auf R18 umgeschrieben
                }

                var patienten = ClassPatienten.GetPatientenHKL(standort, databaseType, guid,currentYear);
                ClassMesswerte.GetSetMesswerteLetzten2Jahre(databaseType, currentYear, patienten, guid);
                ClassDiverseWerte.GetSetLetzteBehandlung(databaseType, currentYear, patienten, guid);
                ClassDiverseWerte.GetSetHausarzt(databaseType, currentYear, patienten, guid);
                ClassDiverseWerte.GetSetKrankenkasse(databaseType, currentYear, patienten, guid);
                ClassMesswerte.GetSetMesswerteLetztesJahr(databaseType, currentYear, patienten, guid);
                ClassDiverseWerte.GetSetArztKontrollen(databaseType, currentYear, patienten, guid);
                ClassMedis.GetSetMedis(databaseType, currentYear, patienten, guid);

                ClassExcel.saveActiveWorkbookAsAndClose("HerzKreislaufDaten" + standort + currentYear + ".xlsm");  // kommt in den Doku Ordner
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
