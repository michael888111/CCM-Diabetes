using System;
using System.Collections.Generic;
using System.Linq;
using AxenitaData_R16.Class;
using AxenitaData_R18.Class;
using AxenitaData2.Class;
using AxenitaDiabetes_HKL.ViewModel;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassMedis
    {
        public static void GetSetMedis(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetMedis");
            var therapyHist2 = new List<ClassData.Medis>();
            if (dbType == "R16")
            {
                therapyHist2 = AxenitaData_R16.Class.ClassDiverseWerte.GetMedis(currentYear, source_instance_id);
            }

            else if (dbType == "R18")
            {
                therapyHist2 = AxenitaData_R18.Class.ClassDiverseWerte.GetMedis(currentYear, source_instance_id);
            }

            else
            {
                therapyHist2 = AxenitaData_R15.Class.ClassDiverseWerte.GetMedis(currentYear, source_instance_id);
            }

            for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
            {
                var patId = patientenListe[i].patientId;

                //in Absprache mit Adrian ausgeblendet und ersetzt:
                //var searchValues = new string[] { "C09AA0" };
                //findMediSetExcelValue(searchValues, "start", "colACE_Hemmer", i, therapyHist2, patId);

                //in Absprache mit Adrian neu eingesetzt weil die Definition erweitert wurde:
                var searchValues = new string[] { "C09A", "C09B", "C09C", "C09D", "C09X" };
                findMediSetExcelValue(searchValues, "start", "colACE_Hemmer", i, therapyHist2, patId);

                //searchValues = new string[] { "A10B" };   //in Absprache mit Reto ausgeblendet und ersetzt
                //findMediSetExcelValue(searchValues, "start", "colOADnichtInsuline", i, therapyHist2, patId);   //in Absprache mit Reto ausgeblendet und ersetzt

                searchValues = new string[] { "A10BA", "A10BB","A10BC", "A10BD", "A10BF", "A10BG", "A10BH", "A10BX" };   //in Absprache mit Reto neu eingesetzt
                findMediSetExcelValue(searchValues, "start", "colOADnichtInsuline", i, therapyHist2, patId);   //in Absprache mit Reto neu eingesetzt

                //neu einfügen GLP-1 ANALOG:
                searchValues = new string[] { "A10BJ" };   //in Absprache mit Reto neu eingesetzt
                findMediSetExcelValue(searchValues, "start", "colGLP1", i, therapyHist2, patId);   //in Absprache mit Reto neu eingesetzt

                //neu einfügen GLP-2 ANALOG:
                searchValues = new string[] { "A10BK" };   //in Absprache mit Reto neu eingesetzt
                findMediSetExcelValue(searchValues, "start", "colGLP2", i, therapyHist2, patId);   //in Absprache mit Reto neu eingesetzt


                searchValues = new string[] { "B01AF0", "B01AE07", "B01AA0" };
                findMediSetExcelValue(searchValues, "start", "colOAK_NOAK", i, therapyHist2, patId);
                
                searchValues = new string[] { "C09CA0" };
                findMediSetExcelValue(searchValues, "start", "colAntagonisten", i, therapyHist2, patId);
                
                searchValues = new string[] { "C08" };
                findMediSetExcelValue(searchValues, "start", "colKalzium", i, therapyHist2, patId);
                
                searchValues = new string[] { "C03" , "R03DC03SETN000000010FILT" };   // R0 war equal ...
                findMediSetExcelValue(searchValues, "start", "colDiuretica", i, therapyHist2, patId);

                searchValues = new string[] { "B01AC" };   
                findMediSetExcelValue(searchValues, "start", "colBetaBlocker", i, therapyHist2, patId);

                searchValues = new string[] { "C07A" };
                findMediSetExcelValue(searchValues, "start", "colThrombozyten", i, therapyHist2, patId);

                searchValues = new string[] { "C01D" };
                findMediSetExcelValue(searchValues, "start", "ColNitrate", i, therapyHist2, patId);

                searchValues = new string[] { "A10A" };
                findMediSetExcelValue(searchValues, "start", "colInsuline", i, therapyHist2, patId);

                searchValues = new string[] { "C10" };
                findMediSetExcelValue(searchValues, "start", "col12Statin", i, therapyHist2, patId);

                searchValues = new string[] { "C10A", "C10B", "A12CC10SELN000000300CPRE", "L04AC10", "M03AC10SPPN", "S01BC10LAFN" };
                findMediSetExcelValue(searchValues, "start", "colLipid_Senker_inkl_Komb", i, therapyHist2, patId);
            }
        }
        private static void findMediSetExcelValue(string[] catalogName, string compareType, string excelColumnName, int excelRow, List<ClassData.Medis> messwerte, Guid patId)
        {
            if (ClassExcel.namesWithinWorkbook.Contains("," + excelColumnName + ","))   // named range exists in current workbook
            {
                var mediPatient = new List<ClassData.Medis>();
                foreach (var v1 in catalogName)
                {
                    if (compareType == "equal")
                    {
                        mediPatient = messwerte.Where(d => d.patient_id == patId && (d.product_atc == v1)).ToList();
                    }
                    else if (compareType == "start")
                    {
                        mediPatient = messwerte.Where(d => d.patient_id == patId && d.product_atc.StartsWith(v1)).ToList();
                    }
                    else if (compareType == "contains")
                    {
                        mediPatient = messwerte.Where(d => d.patient_id == patId && d.product_atc.Contains(v1)).ToList();
                    }
                    else
                    {
                        
                        // error
                    }
                    if (mediPatient.Any()) { break; }
                }

                if (mediPatient.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", excelRow, excelColumnName, "Ja");
                }
                else
                {
                    ClassExcel.setValue("1. Datenerfassung", excelRow, excelColumnName, "Nein");
                }
            }
        }

    }
}
