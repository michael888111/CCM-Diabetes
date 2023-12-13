using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using AxenitaData_R16.Class;
using AxenitaData_R18.Class;
using AxenitaData2.Class;
using AxenitaDiabetes_HKL.ViewModel;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassMesswerte
    {
        //public static void GetMesswerteLetzten2Jahre(string Db, List<ClassData.CurrentPatient> patientenListe)
        public static void GetSetMesswerteLetzten2Jahre(string dbType , int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetMesswerteLetzten2Jahre");
            var messwerte = new List<ClassData.Messwerte>();
            if (dbType == "R16")
            {
                messwerte = AxenitaData_R16.Class.ClassMesswerte.GetMesswerteLetzten2Jahre(currentYear, source_instance_id);
            }
            else if (dbType == "R18")
            {
                messwerte = AxenitaData_R18.Class.ClassMesswerte.GetMesswerteLetzten2Jahre(currentYear, source_instance_id);
            }
            else
            {
                messwerte = AxenitaData_R15.Class.ClassMesswerte.GetMesswerteLetzten2Jahre(currentYear, source_instance_id);
            }
            for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
            {
                var patId = patientenListe[i].patientId;
                var messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Gewicht" && d.value!=null).OrderByDescending (o=>o.analyseTime) ;
                if (messwertPatient.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colGewicht", messwertPatient.First().value);
                }
                messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Grösse" && d.value != null).OrderByDescending(o => o.analyseTime);
                if (messwertPatient.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colBMI_Groesse", messwertPatient.First().value);
                }
                var messwertPatient2 = messwerte.Where(d => d.patientId == patId && d.catalogName == "RiskAgla" && d.value != null).OrderBy(o => o.analyseTime);
                if (messwertPatient2.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colArribaAgla", "Ja");
                }
                messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "RiskArriba" && d.value != null).OrderBy(o => o.analyseTime);
                if (messwertPatient.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colArribaAgla", "Ja");
                }
                var searchValues = new string[] { "Auge", "Ophthalmologische Diabeteskontrolle" };
                findMesswertSetExcelValue(searchValues, "contains", "colAugenuntersuchung", i, messwerte, patId, "YesNo");

            }
        }
 
        public static void GetSetMesswerteLetztesJahr(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetMesswerteLetztesJahr");
            var messwerte = new List<ClassData.Messwerte>();
            if (dbType == "R16")
            {
                messwerte = AxenitaData_R16.Class.ClassMesswerte.GetMesswerteLetztesJahr(currentYear, source_instance_id);
            }
            else if (dbType == "R18")
            {
                messwerte = AxenitaData_R18.Class.ClassMesswerte.GetMesswerteLetztesJahr(currentYear, source_instance_id);
            }
            else
            {
                messwerte = AxenitaData_R15.Class.ClassMesswerte.GetMesswerteLetztesJahr(currentYear, source_instance_id);
            }
            /*
            var summary = from order in messwerte
                          group order by order.analyseCode into g
                          select new
                          {
                              analyseCode = g.FirstOrDefault().analyseCode,
                              Total = g.Count()
                          };
            var s1 = summary.OrderBy(o=>o.analyseCode).ToList();
            */
            
            for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
            {
                var patId = patientenListe[i].patientId;
                var messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "CCKoMPA") ;
                var totalWerte = 0;
                if (messwertPatient.Any())
                {
                    totalWerte = messwertPatient.Count();
                }
                messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "CCAndere");
                if (messwertPatient.Any())
                {
                    totalWerte = totalWerte + messwertPatient.Count();
                }
                if (totalWerte > 0)
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colKontrolleMPA", totalWerte.ToString());
                }
                messwertPatient = messwerte.Where(d => d.patientId == patId && (d.catalogName == "Beratung Ernährung" || d.catalogName == "Ernährungsberatung"));
                if (messwertPatient.Any())
                {
                    ClassExcel.setValueYesNo("1. Datenerfassung", i, "colBeratungGewicht", messwertPatient.ToList()[0].value);
                }

                var searchValues = new string[] { "Bewegungsberatung" };
                findMesswertSetExcelValue(searchValues, "equal", "colBeratungBewegung", i, messwerte,patId, "YesNo");
                searchValues = new string[] { "Nikotinberatung" };
                findMesswertSetExcelValue(searchValues, "equal", "col2RaucherBeratung", i, messwerte, patId,"YesNo");
                searchValues = new string[] { "Cholesterin" };
                findMesswertSetExcelValue(searchValues, "start", "colT_Chol_HDL", i, messwerte, patId,"Value");
                searchValues = new string[] { "Fusskontrolle" };
                findMesswertSetExcelValue(searchValues, "contains", "colFuss", i, messwerte, patId, "YesNo");
                searchValues = new string[] { "LDL-Cholesterin" };
                findMesswertSetExcelValue(searchValues, "equal", "colLDL", i, messwerte, patId, "Value");
                searchValues = new string[] { "Glucose nüchtern" };
                findMesswertSetExcelValue(searchValues, "equal", "colLaborALAT", i, messwerte, patId, "Yes");
                searchValues = new string[] { "CK" };
                findMesswertSetExcelValue(searchValues, "start", "colLaborCK", i, messwerte, patId, "Yes");
                searchValues = new string[] { "Nikotin" };
                findMesswertSetExcelValue(searchValues, "start", "col2Raucher", i, messwerte, patId, "YesNo");
                searchValues = new string[] { "Creatinin" };
                findMesswertSetExcelValue(searchValues, "equal", "colKrea", i, messwerte, patId, "Yes");
                searchValues = new string[] { "ALAT", "ASAT" };
                findMesswertSetExcelValue(searchValues, "contains", "colGlu", i, messwerte, patId, "Value");
                searchValues = new string[] { "ACR", "MIKA" };
                findMesswertSetExcelValue(searchValues, "equal", "colAcr_Mika", i, messwerte, patId, "Yes");

                //neu eingefügt OrgSchaden:
                searchValues = new string[] { "Endorganschaden" };
                findMesswertSetExcelValue(searchValues, "equal", "colOrgSchaden", i, messwerte, patId, "Yes");

                searchValues = new string[] { "CREA" , "KREA" };
                findMesswertAnalyseCodeSetExcelValue(searchValues, "equal", "COL5Kreatinin", i, messwerte, patId, "YesNo");

                searchValues = new string[] { "MIKA", "ACR", "ALBUU", "ALBUSPOT" };
                findMesswertAnalyseCodeSetExcelValue(searchValues, "start", "colMikro", i, messwerte, patId, "YesNo");

                searchValues = new string[] { "MediPlan abgegeben" };
                findMesswertSetExcelValue(searchValues, "equal", "colMediblatt", i, messwerte, patId, "YesNo");
 
                searchValues = new string[] { "1 Minute Sit to Stand Test" };
                findMesswertSetExcelValue(searchValues, "equal", "col1MinStS", i, messwerte, patId, "");

                searchValues = new string[] { "Medikationskontrolle: Indikation und Interaktion" };
                findMesswertSetExcelValue(searchValues, "equal", "colInteraktionsCheck", i, messwerte, patId, "YesNo");

                

                // Blutdruck
                messwertPatient = messwerte.Where(d => d.patientId == patId && (d.analyseCode == "BDsyst" || d.analyseCode == "BDdiast" || d.analyseCode == "BDsyst." || d.analyseCode == "BDdiast.")) //"BD syst." und "BD diast." vorläufig testweise rausnehmen ud ..ersetzen
                    .OrderBy (o=>o.analyseTime).ThenByDescending(o=>o.analyseCode);
                var messwertPatient2 = messwertPatient.ToList();
                if (messwertPatient2.Count() > 1)   //1
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[0].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[1].value);
                }
                if (messwertPatient2.Count() > 3)  //3
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[2].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[3].value);
                }
                if (messwertPatient2.Count() > 5)  //5
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[4].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[5].value);
                }
                if (messwertPatient2.Count() > 6)  // 6    // take last one   //testweise ausgelbendet
              //   if (messwertPatient2.Count() > 7)  // take last one
                    {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[messwertPatient2.Count - 2].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[messwertPatient2.Count - 1].value);
                }
                // Hb1c
                if (ClassExcel.namesWithinWorkbook.Contains(",HbWert1,"))   // named range exists in current workbook
                {
                    messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode.StartsWith("HbA1", StringComparison.OrdinalIgnoreCase) && d.unitName=="%" && d.value !="").OrderBy(o => o.analyseTime);
                    messwertPatient2 = messwertPatient.ToList();
                    if (messwertPatient2.Count() > 0) ClassExcel.setValue("1. Datenerfassung", i, "HbWert1", messwertPatient2[0].value);
                    if (messwertPatient2.Count() > 1) ClassExcel.setValue("1. Datenerfassung", i, "HbWert2", messwertPatient2[1].value);
                    if (messwertPatient2.Count() > 2) ClassExcel.setValue("1. Datenerfassung", i, "HbWert3", messwertPatient2[2].value);
                    if (messwertPatient2.Count() > 3) ClassExcel.setValue("1. Datenerfassung", i, "HbWert4", messwertPatient2[3].value);
                }
                // LDL
                if (ClassExcel.namesWithinWorkbook.Contains(",LDL_Wert1,"))   // named range exists in current workbook
                {
                    messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "LDL" && d.value != "").OrderBy(o => o.analyseTime);
                    messwertPatient2 = messwertPatient.ToList();
                    if (messwertPatient2.Count() > 0) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert1", messwertPatient2[0].value);
                    if (messwertPatient2.Count() > 1) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert2", messwertPatient2[1].value);
                    if (messwertPatient2.Count() > 2) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert3", messwertPatient2[2].value);
                    if (messwertPatient2.Count() > 3) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert4", messwertPatient2[3].value);
                }

            }
        }
        private static void findMesswertSetExcelValue(string[] catalogName, string compareType, string excelColumnName, int excelRow, List<ClassData.Messwerte> messwerte, Guid patId, string valueType)
        {
            if (excelColumnName == "colAcr_Mika") 
            { 
            }

            if (ClassExcel.namesWithinWorkbook.Contains("," + excelColumnName +","))   // named range exists in current workbook
            {
                var messwertPatient = new List<ClassData.Messwerte>();
                foreach (var v1 in catalogName)
                {
                    if (compareType == "equal")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && (d.catalogName == v1)).ToList();
                    }
                    else if (compareType == "start")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName.StartsWith(v1)).ToList();
                    }
                    else if (compareType == "contains")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName.Contains(v1)).ToList();
                    }
                    else
                    {
                        // error
                    }
                    if (messwertPatient.Any()) { break; }
                }

                if (messwertPatient.Any())
                {
                    messwertPatient.OrderByDescending(o => o.analyseTime);  // take last one
                    if (valueType == "YesNo")
                    {
                        ClassExcel.setValueYesNo("1. Datenerfassung", excelRow, excelColumnName, messwertPatient.ToList()[0].value);
                    }
                    else if (valueType == "Yes")
                    {
                        ClassExcel.setYes("1. Datenerfassung", excelRow, excelColumnName);
                    }
                    else  // value
                    {
                        ClassExcel.setValue("1. Datenerfassung", excelRow, excelColumnName, messwertPatient.ToList()[0].value);
                    }

                }
            }
        }
        private static void findMesswertAnalyseCodeSetExcelValue(string[] AnalyseCode, string compareType, string excelColumnName, int excelRow, List<ClassData.Messwerte> messwerte, Guid patId, string valueType)
        {
            if (ClassExcel.namesWithinWorkbook.Contains("," + excelColumnName +","))   // named range exists in current workbook
            {
                var messwertPatient = new List<ClassData.Messwerte>();
                foreach (var v1 in AnalyseCode)
                {
                    if (compareType == "equal")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && (d.analyseCode == v1)).ToList();
                    }
                    else if (compareType == "start")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode.StartsWith(v1)).ToList();
                    }
                    else if (compareType == "contains")
                    {
                        messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode.Contains(v1)).ToList();
                    }
                    else
                    {
                        // error
                    }
                    if (messwertPatient.Any()) { break; }
                }

                if (messwertPatient.Any())
                {
                    messwertPatient.OrderByDescending(o => o.analyseTime);  // take last one
                    if (valueType == "YesNo")
                    {
                        //ClassExcel.setValueYesNo("1. Datenerfassung", excelRow, excelColumnName, messwertPatient.ToList()[0].value);
                        ClassExcel.setYes("1. Datenerfassung", excelRow, excelColumnName);
                    }
                    else if (valueType == "Yes")
                    {
                        ClassExcel.setYes("1. Datenerfassung", excelRow, excelColumnName);
                    }
                    else  // value
                    {
                        ClassExcel.setValue("1. Datenerfassung", excelRow, excelColumnName, messwertPatient.ToList()[0].value);
                    }

                }
                else   // nicht gefunden
                {
                    if (valueType == "YesNo")
                    {
                        ClassExcel.setNo("1. Datenerfassung", excelRow, excelColumnName);
                    }
                }
            }
        }
    }
}
