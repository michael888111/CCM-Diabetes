using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using AxenitaData2.Class;
using AxenitaData_R16.Class;
using AxenitaData_R15.Class;
using AxenitaData_R18.Class;
using AxenitaDiabetes_HKL.ViewModel;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassPatienten
    {
         public static List<ClassData.CurrentPatient> GetPatientenDiabetes(string standort, string databaseType, Guid source_instance_id,int currentYear)  //hier werden Daten gelesen und id Struktur eingelesen
         {
            var patienten2 = new List<ClassData.CurrentPatient>();
            if (databaseType == "R16")
            {
                ClassPointer.w100.UpdateLabelContent("R16 Diabetes Patienten suchen");
                patienten2 = AxenitaData_R16.Class.ClassPatienten.GetDiabetesPatienten(standort, databaseType, source_instance_id, currentYear);
            }
            else if (databaseType == "R18")
            {
                ClassPointer.w100.UpdateLabelContent("R18 Diabetes Patienten suchen");
                patienten2 = AxenitaData_R18.Class.ClassPatienten.GetDiabetesPatienten(standort, databaseType, source_instance_id, currentYear);
            }
            else
            {
                ClassPointer.w100.UpdateLabelContent("R15 Diabetes Patienten suchen");
                patienten2 = AxenitaData_R15.Class.ClassPatienten.GetDiabetesPatienten(standort, databaseType, source_instance_id, currentYear);
            }

            ClassPointer.w100.UpdateLabelContent("Excel Patienten Daten ausfüllen");
            ClassExcel.setValue3("1. Datenerfassung", 0, "colStandort", standort);
            ClassExcel.setValue3("1. Datenerfassung", 0, "colErfassungszeitraum", currentYear.ToString());
            for (int i = 0; i < patienten2.Count; i++)
            {
                ClassExcel.setValue2("1. Datenerfassung", i, "colKG_Nr", patienten2[i].patientNr.ToString());
                ClassExcel.setValue2("1. Datenerfassung", i, "colName", patienten2[i].Lastname);
                ClassExcel.setValue2("1. Datenerfassung", i, "colVorname", patienten2[i].Firstname);
                if (patienten2[i].passive == true)
                {
                    ClassExcel.setValue2("1. Datenerfassung", i, "colPassiv", patienten2[i].passive.ToString());
                }
                ClassExcel.setValue2("1. Datenerfassung", i, "colDiagnose", patienten2[i].diagnoseCode);
                ClassExcel.setValue2("1. Datenerfassung", i, "colDiagnoseICPC2", patienten2[i].ICPC2Diagnosis);
                // ClassExcel.setValueDate2("1. Datenerfassung", i, "colVerstorben", patienten2[i].deceased_date);
                if (patienten2[i].gender == "FEMALE") { ClassExcel.setValue2("1. Datenerfassung", i, "colGeschlecht", "weiblich"); }
                else { ClassExcel.setValue2("1. Datenerfassung", i, "colGeschlecht", "männlich"); }
                ClassExcel.setValueDate2("1. Datenerfassung", i, "colGebDatum", Convert.ToDateTime(patienten2[i].birthdate));

               
                if (patienten2[i].deceased != null)
               {
                    ClassExcel.setValueDate2("1. Datenerfassung", i, "colVerstorben", Convert.ToDateTime(patienten2[i].deceased));
                }
            }
            return patienten2;
        }
        public static List<ClassData.CurrentPatient> GetPatientenHKL(string standort, string databaseType, Guid source_instance_id,int currentYear)
         {
            var patienten2 = new List<ClassData.CurrentPatient>();
            if (databaseType == "R16")
            {
                ClassPointer.w100.UpdateLabelContent("R16 HKL Patienten suchen");
                patienten2 = AxenitaData_R16.Class.ClassPatienten.GetHKLPatienten(standort, databaseType, source_instance_id, currentYear);
            }
            else if (databaseType == "R18")
            {
                ClassPointer.w100.UpdateLabelContent("R18 HKL Patienten suchen");
                patienten2 = AxenitaData_R18.Class.ClassPatienten.GetHKLPatienten(standort, databaseType, source_instance_id, currentYear);
            }
            else
            {
                ClassPointer.w100.UpdateLabelContent("R15 HKL Patienten suchen");
                patienten2 = AxenitaData_R15.Class.ClassPatienten.GetHKLPatienten(standort, databaseType, source_instance_id, currentYear);
            }

            ClassPointer.w100.UpdateLabelContent("Excel Patienten Daten ausfüllen");
            ClassExcel.setValue3("1. Datenerfassung", 0, "colStandort", standort);
            ClassExcel.setValue3("1. Datenerfassung", 0, "colErfassungszeitraum", currentYear.ToString());
            for (int i = 0; i < patienten2.Count; i++)
            {
                ClassExcel.setValue2("1. Datenerfassung", i, "colKG_Nr", patienten2[i].patientNr.ToString());
                ClassExcel.setValue2("1. Datenerfassung", i, "colName", patienten2[i].Lastname);
                ClassExcel.setValue2("1. Datenerfassung", i, "colVorname", patienten2[i].Firstname);
                if (patienten2[i].passive == true)
                {
                    ClassExcel.setValue2("1. Datenerfassung", i, "colPassiv", patienten2[i].passive.ToString());
                }
                ClassExcel.setValue2("1. Datenerfassung", i, "colDiagnose", patienten2[i].diagnoseCode);
                // ClassExcel.setValueDate2("1. Datenerfassung", i, "colVerstorben", patienten2[i].deceased_date);
                if (patienten2[i].gender == "FEMALE") { ClassExcel.setValue2("1. Datenerfassung", i, "colGeschlecht", "weiblich"); }
                else { ClassExcel.setValue2("1. Datenerfassung", i, "colGeschlecht", "männlich"); }
                ClassExcel.setValueDate2("1. Datenerfassung", i, "colGebDatum", Convert.ToDateTime(patienten2[i].birthdate));
                if (patienten2[i].deceased != null)
                {
                    ClassExcel.setValueDate2("1. Datenerfassung", i, "colVerstorben", Convert.ToDateTime(patienten2[i].deceased));
                }
            }
            return patienten2;
        }
    }
}
