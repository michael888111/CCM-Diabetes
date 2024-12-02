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
        public static void GetSetMesswerteLetzten2Jahre(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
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
                // // testweise ausgeblendet Start:
                //   var patId = patientenListe[i].patientId;
                //      var messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Gewicht" && d.value!=null).OrderByDescending (o=>o.analyseTime) ;  //testweise ausgeblendet
                // // var messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Gewicht" && d.value != null).OrderByDescending(o => o.analyseTime);   //testweise eingeblendet
                //  if (messwertPatient.Any())
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "colGewicht", messwertPatient.First().value); //First
                //  }
                ////  testweise ausgeblendet Ende


                //Test start - eingefügt
                var patId = patientenListe[i].patientId;
                var messwertPatient = messwerte
                    .Where(d => d.patientId == patId && d.catalogName == "Gewicht" && d.value != "" && d.analyseTime != null)
                    .OrderByDescending(o => o.analyseTime);
                //Test Ende 

                if (messwertPatient.Any())
                {
                    var latestMesswert = messwertPatient.First(); // Der neueste Eintrag nach analyseTime
                    ClassExcel.setValue("1. Datenerfassung", i, "colGewicht", latestMesswert.value);
                }



                // messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Grösse" && d.value != null).OrderBy(o => o.analyseTime).ThenByDescending(o => o.analyseCode); ; //testweise ausgeblendet

                //Test start - eingefügt
                var messwertPatientGrösse = messwerte
                    .Where(d => d.patientId == patId && d.catalogName == "Grösse" && d.value != "" && d.analyseTime != null)
                    .OrderByDescending(o => o.analyseTime);
                //Test Ende 

                if (messwertPatientGrösse.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colBMI_Groesse", messwertPatientGrösse.First().value);
                }



                var messwertPatient2 = messwerte.Where(d => d.patientId == patId && d.catalogName == "RiskAgla" || d.catalogName == "HKL Risiko AGLA" && d.value != null).OrderBy(o => o.analyseTime);
                if (messwertPatient2.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colArribaAgla", "Ja");
                }
                messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "RiskArriba" || d.catalogName == "HKL Risiko ARRIBA" && d.value != null).OrderBy(o => o.analyseTime);
                if (messwertPatient.Any())
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "colArribaAgla", "Ja");
                }

            // nur für Testzwecke:
           //     if(patId == Guid.Parse("6A6ED1C4-85C3-5C43-85DD-038AC2072ECB"))
           //     {

            //       }

                var valueEyes = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Ophthalmologische Diabeteskontrolle" || m.catalogName=="Auge"))
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("colAugenuntersuchung", i, valueEyes, patId);

                //gem. Reto soll künftig Nikotinabusus Auswertungsjahr + VJ sein - dh. Verlegung innert 2 Jahre:
                var valNikotin = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Nikotinabusus"))  //Soll: Auswertungsjahr + VJ
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("col2Raucher", i, valNikotin, patId);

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
                //var messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "CCKoMPA");     //alte biometrische Daten
                var messwertPatient = messwerte.Where(d => d.patientId == patId && d.catalogName == "Chronic Care Kontrolle durch MPA");     //neue biometrische Daten

                var totalWerte = 0;
                if (messwertPatient.Any())
                {
                    totalWerte = messwertPatient.Count();
                    if (totalWerte > 0)
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colKontrolleMPA", totalWerte.ToString());
                    }
                }
                //   messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "CCAndere");    //alte biometrische Daten
                //  messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode == "Chronic Care Beratung, andere Berufe");    //testweise ausgeblendet, weil dies ins leere geht
                //  if (messwertPatient.Any())
                //  {
                //     totalWerte = totalWerte + messwertPatient.Count();
                // }
                //    if (totalWerte > 0)
                //   {
                //      ClassExcel.setValue("1. Datenerfassung", i, "colKontrolleMPA", totalWerte.ToString());
                // }

                //Chronic Care Beratung, andere Berufe

                var valBeratungGewicht = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Beratung Ernährung" || m.catalogName == "Ernährungsberatung"))
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("colBeratungGewicht", i, valBeratungGewicht, patId);

                var valBeratungBewegung = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Bewegungsberatung"))
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("colBeratungBewegung", i, valBeratungBewegung, patId);

                var valBeratungNikotin = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Nikotinberatung"))   //Soll: Auswertungsjahr
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("col2RaucherBeratung", i, valBeratungNikotin, patId);

                var searchValues = new string[] { "Cholesterin" };
                findMesswertSetExcelValue(searchValues, "start", "colT_Chol_HDL", i, messwerte, patId, "Value");


                //testweise ausblenden:
                // searchValues = new string[] { "Fusskontrolle", "Diabetische Fusskontrolle" };                      //   Diabetische Fusskontrolle testweise erweitert auf Diabetische Fusskontrolle
                //findMesswertSetExcelValue(searchValues, "contains", "colFuss", i, messwerte, patId, "YesNo");

                //testweise einblenden:


                var valueFuss = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Diabetische Fusskontrolle" || m.catalogName.Contains("Fusskontrolle"))).Select(m => m.value).ToList();
                SetYesNoEmpty("colFuss", i, valueFuss, patId);


                searchValues = new string[] { "LDL-Cholesterin" };
                //   searchValues = new string[] { "LDL-Cholesterin", "LDL-Cholesterin (Friedewald-Formel)"  };   //testweise verwendet
                findMesswertSetExcelValue(searchValues, "equal", "colLDL", i, messwerte, patId, "Value");
                searchValues = new string[] { "Glucose nüchtern" };
                findMesswertSetExcelValue(searchValues, "equal", "colLaborALAT", i, messwerte, patId, "Yes");
                searchValues = new string[] { "CK" };
                findMesswertSetExcelValue(searchValues, "start", "colLaborCK", i, messwerte, patId, "Yes");   //testEintrag - steht hier was bei allen oder nur bei biometr?
                                                                                                              //alt:   searchValues = new string[] { "Nikotinabusus" };   //neu: Nikotingebrauch (0=kein 1= >1Zig/Tag)


                //gem. Reto soll künftig Nikotinabusus Auswertungsjahr + VJ sein - dh. Verlegung innert 2 Jahre:
             //   var valNikotin = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Nikotinabusus"))  //Soll: Auswertungsjahr + VJ
             //       .Select(m => m.value).ToList();
             //   SetYesNoEmpty("col2Raucher", i, valNikotin, patId);


                if(patId == Guid.Parse("FE62595E-ABC2-5B27-9906-68513ECB13F7"))
                {
                   
                }

                var creatinin = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Creatinin"))
                    .Select(m => m.value).ToList();
                SetYesIfNotEmpty("COL5Kreatinin", i, creatinin);

                searchValues = new string[] { "ALAT", "ASAT" };
                findMesswertSetExcelValue(searchValues, "contains", "colGlu", i, messwerte, patId, "Value");
                searchValues = new string[] { "ACR", "MIKA" };
                findMesswertSetExcelValue(searchValues, "equal", "colAcr_Mika", i, messwerte, patId, "Yes");

                //neu eingefügt OrgSchaden: //gem. Reto muss dies ebenfalls id aktuelle Jahr + VJ verlegtwerden --> noch offen
                searchValues = new string[] { "Endorganschaden" };
                findMesswertSetExcelValue(searchValues, "equal", "colOrgSchaden", i, messwerte, patId, "Yes");

                //testweise ausgeblendet:
             //   var valKreatinin = messwerte.Where(m => m.patientId == patId && (m.catalogName == "KREA" || m.catalogName == "CREA" || m.catalogName == "Creatinin"))
             //       .Select(m => m.value).ToList();
             //   SetYesNoEmpty("COL5Kreatinin", i, valKreatinin, patId);

 
                searchValues = new string[] { "MIKA", "ACR", "ALBUU", "ALBUSPOT", "ALB" };
                findMesswertAnalyseCodeSetExcelValue(searchValues, "start", "colMikro", i, messwerte, patId, "YesNo");



                var valMediPlan = messwerte.Where(m => m.patientId == patId && (m.catalogName == "MediPlan abgegeben"))
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("colMediblatt", i, valMediPlan, patId);

                searchValues = new string[] { "1 Minute Sit to Stand Test" };
                findMesswertSetExcelValue(searchValues, "equal", "col1MinStS", i, messwerte, patId, "");

                var valInterCheck = messwerte.Where(m => m.patientId == patId && (m.catalogName == "Medikationskontrolle: Indikation und Interaktion"))
                    .Select(m => m.value).ToList();
                SetYesNoEmpty("colInteraktionsCheck", i, valInterCheck, patId);
                

                // Blutdruck_Test neu 3. Versuch - läuft nicht richtig:
                // messwertPatient = messwerte
                //.Where(d => d.patientId == patId &&
                //(d.catalogName == "Blutdruck systolisch" ||
                // d.catalogName == "Blutdruck diastolisch" ||
                // d.catalogName == "BD systolisch" ||
                // d.catalogName == "BD diastolisch"))
                //.OrderByDescending(o => o.analyseTime)  // Sortiert nach Analysezeit, neueste Messung zuerst
                //.ThenByDescending(o => o.catalogName == "Blutdruck systolisch" || o.catalogName == "BD systolisch" ? 0 : 1)  // Systolisch zuerst
                //.ThenByDescending(o => o.catalogName == "Blutdruck diastolisch" || o.catalogName == "BD diastolisch" ? 0 : 1)  // Diastolisch danach
                //.ToList();

                // // test3 - Ende

                // messwertPatient = messwerte

                //   .Where(d => d.patientId == patId && (d.catalogName == "Blutdruck systolisch" || d.catalogName == "Blutdruck diastolisch" || d.catalogName == "BD systolisch" || d.catalogName == "BD diastolisch"))
                //// .Where(d => d.patientId == patId && (d.catalogName == "BD systolisch" || d.catalogName == "Blutdruck systolisch" || d.catalogName == "BD diastolisch" || d.catalogName == "Blutdruck diastolisch"))
                ////  .Where(d => d.patientId == patId && (d.catalogName == "Blutdruck diastolisch (5 Minuten sitzend)" || d.catalogName == "Blutdruck systolisch (5 Minuten sitzend)" || d.catalogName == "BD diastolisch" || d.catalogName == "BD systolisch"))
                //// .OrderByDescending(o => o.analyseTime)

                ////.ThenBy(o => o.catalogName == "Blutdruck systolisch" || o.catalogName == "BD systolisch" ? 0 : 1)
                //// .ThenBy(o => o.catalogName == "Blutdruck systolisch (5 Minuten sitzend)" || o.catalogName == "Blutdruck diastolisch (5 Minuten sitzend)" ? 0 : 1)
                //.OrderByDescending(o => o.analyseTime)  //OrderByDescending
                //.ThenByDescending(o => o.catalogName == "BD systolisch" || o.catalogName == "Blutdruck systolisch" ? 0 : 1)  //ThenByDescending
                //.ThenByDescending(o => o.catalogName == "BD diastolisch" || o.catalogName == "Blutdruck diastolisch" ? 0 : 1)  //ThenByDescending
                // .ToList();


                // var messwertPatient2 = messwertPatient.ToList();


                // if (messwertPatient2.Count() > 1) //>1
                // {
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[0].value);
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[1].value);
                // }
                // if (messwertPatient2.Count() > 3)  //>3
                // {
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[2].value);
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[3].value);
                // }
                // if (messwertPatient2.Count() > 5)  //>5
                // {
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[4].value);
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[5].value);
                // }
                // if (messwertPatient2.Count() > 7)  //>7
                // {
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[6].value);
                //     ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[7].value);
                // }


                //vorläufig einblenden:

                //Blutdruck neu:
                var systolisch =  messwerte
               .Where(d => d.patientId == patId &&
               (d.catalogName == "Blutdruck systolisch" || d.catalogName == "BD systolisch"))
               //.Where(d => d.value != "")
               .OrderByDescending(o => o.analyseTime)
               .ToList();
                var diastolisch = messwerte
               .Where(d => d.patientId == patId &&
               (d.catalogName == "Blutdruck diastolisch" || d.catalogName == "BD diastolisch"))
               //.Where(d => d.value != "")
               .OrderByDescending(o => o.analyseTime)
               .ToList();

                var maxSystolisch = Math.Min(systolisch.Count, 4);
                var maxDiastolisch = Math.Min(diastolisch.Count, 4);

                for(int index_systolisch = 0; index_systolisch < maxSystolisch; index_systolisch++)
                {
                    var index = index_systolisch + 1;
                    ClassExcel.setValue("1. Datenerfassung", i, $"BlutdruckS{index}", systolisch[index_systolisch].value);
                }
                for (int index_diastolisch = 0; index_diastolisch < maxDiastolisch; index_diastolisch++)
                {
                    var index = index_diastolisch + 1;
                    ClassExcel.setValue("1. Datenerfassung", i, $"BlutdruckD{index}", diastolisch[index_diastolisch].value);
                }

                /*var messwertPatient2 = messwertPatient.ToList();
                if (messwertPatient2.Count() > 1) //>1
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[0].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[1].value);
                }
                if (messwertPatient2.Count() > 3)  //>3
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[2].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[3].value);
                }
                if (messwertPatient2.Count() > 5)  //>5
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[4].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[5].value);
                }
                if (messwertPatient2.Count() > 7)  //>7
                {
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[6].value);
                    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[7].value);
                }*/

                //vorläufig einblenden - Ende
                //3. Versuch Ende 



                // Blutdruck_Test neu 2. Versuch  //Blutdruck systolisch (5 Minuten sitzend)

                //  messwertPatient = messwerte

                //  .Where(d => d.patientId == patId && (d.catalogName == "Blutdruck systolisch" || d.catalogName == "Blutdruck diastolisch" || d.catalogName == "BD systolisch" || d.catalogName == "BD diastolisch"))
                //// .Where(d => d.patientId == patId && (d.catalogName == "BD systolisch" || d.catalogName == "Blutdruck systolisch" || d.catalogName == "BD diastolisch" || d.catalogName == "Blutdruck diastolisch"))
                // //  .Where(d => d.patientId == patId && (d.catalogName == "Blutdruck diastolisch (5 Minuten sitzend)" || d.catalogName == "Blutdruck systolisch (5 Minuten sitzend)" || d.catalogName == "BD diastolisch" || d.catalogName == "BD systolisch"))
                // // .OrderByDescending(o => o.analyseTime)

                // //.ThenBy(o => o.catalogName == "Blutdruck systolisch" || o.catalogName == "BD systolisch" ? 0 : 1)
                // // .ThenBy(o => o.catalogName == "Blutdruck systolisch (5 Minuten sitzend)" || o.catalogName == "Blutdruck diastolisch (5 Minuten sitzend)" ? 0 : 1)
                // .OrderByDescending(o => o.analyseTime)  //OrderByDescending
                // .ThenByDescending(o => o.catalogName == "BD systolisch" || o.catalogName == "Blutdruck systolisch" ? 0 : 1)  //ThenByDescending
                // .ThenByDescending(o => o.catalogName == "BD diastolisch" || o.catalogName == "Blutdruck diastolisch" ? 0 : 1)  //ThenByDescending
                //  .ToList();


                //  var messwertPatient2 = messwertPatient.ToList();
                //  if (messwertPatient2.Count() > 1) //>1
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[0].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[1].value);
                //  }
                //  if (messwertPatient2.Count() > 3)  //>3
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[2].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[3].value);
                //  }
                //  if (messwertPatient2.Count() > 5)  //>5
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[4].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[5].value);
                //  }
                //  if (messwertPatient2.Count() > 7)  //>7
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[6].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[7].value);
                //  }


                // Blutdruck_Test neu 2. Versuch Ende

                // Blutdruck_Test neu 1. Versuch - ausblenden weil Index nicht funktioniert:
                //messwertPatient = messwerte.Where(d => d.patientId == patId && (d.catalogName == "Blutdruck diastolisch" || d.catalogName == "Blutdruck systolisch" || d.catalogName == "Blutdruck diastolisch" || d.catalogName == "BD systolisch"))
                //    .OrderByDescending(o => o.analyseTime).OrderByDescending(o => o.catalogName);   //ThenByDescending
                //var messwertPatient2 = messwertPatient.ToList();
                //if (messwertPatient2.Count() > 1)   //1
                //{
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[0].value);  //BlutdruckS1
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[1].value);  //BlutdruckD1
                //}
                //if (messwertPatient2.Count() > 3)  //3
                //{
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[2].value);
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[3].value);
                //}
                //if (messwertPatient2.Count() > 5)  //5
                //{
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[4].value);
                //    ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[5].value);
                //}
                //if (messwertPatient2.Count() > 6)  // 6    // take last one   //testweise ausgelbendet
                //    if (messwertPatient2.Count() > 7)  // take last one
                //    {
                //        ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[messwertPatient2.Count - 2].value);
                //        ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[messwertPatient2.Count - 1].value);
                //    }

                // Blutdruck_Test Ende


                //  // Blutdruck_alt:
                //  messwertPatient = messwerte.Where(d => d.patientId == patId && (d.analyseCode == "BDsyst" || d.analyseCode == "BDdiast" || d.analyseCode == "BDsyst." || d.analyseCode == "BDdiast.")) //"BD syst." und "BD diast." vorläufig testweise rausnehmen ud ..ersetzen
                //      .OrderByDescending (o=>o.analyseTime).ThenByDescending(o=>o.analyseCode);   //ThenByDescending
                //  var messwertPatient2 = messwertPatient.ToList();
                //  if (messwertPatient2.Count() > 1)   //1
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS1", messwertPatient2[0].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD1", messwertPatient2[1].value);
                //  }
                //  if (messwertPatient2.Count() > 3)  //3
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS2", messwertPatient2[2].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD2", messwertPatient2[3].value);
                //  }
                //  if (messwertPatient2.Count() > 5)  //5
                //  {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS3", messwertPatient2[4].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD3", messwertPatient2[5].value);
                //  }
                //  if (messwertPatient2.Count() > 6)  // 6    // take last one   //testweise ausgelbendet
                ////   if (messwertPatient2.Count() > 7)  // take last one
                //      {
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckS4", messwertPatient2[messwertPatient2.Count - 2].value);
                //      ClassExcel.setValue("1. Datenerfassung", i, "BlutdruckD4", messwertPatient2[messwertPatient2.Count - 1].value);
                //  }
                //  // Blutdruck_alt_Ende:


                // Hb1c
                if (ClassExcel.namesWithinWorkbook.Contains(",HbWert1,"))   // named range exists in current workbook
                {
                    messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode.StartsWith("HbA1", StringComparison.OrdinalIgnoreCase) && d.unitName == "%" && d.value != "").OrderByDescending(o => o.analyseTime);
                    var messwertPatient2 = messwertPatient.ToList();
                    if (messwertPatient2.Count() > 0) ClassExcel.setValue("1. Datenerfassung", i, "HbWert1", messwertPatient2[0].value);
                    if (messwertPatient2.Count() > 1) ClassExcel.setValue("1. Datenerfassung", i, "HbWert2", messwertPatient2[1].value);
                    if (messwertPatient2.Count() > 2) ClassExcel.setValue("1. Datenerfassung", i, "HbWert3", messwertPatient2[2].value);
                    if (messwertPatient2.Count() > 3) ClassExcel.setValue("1. Datenerfassung", i, "HbWert4", messwertPatient2[3].value);
                }
                // LDL
                if (ClassExcel.namesWithinWorkbook.Contains(",LDL_Wert1,"))   // named range exists in current workbook
                {
                    //  messwertPatient = messwerte.Where(d => d.patientId == patId && (d.analyseCode == "LDL" || d.analyseCode == "LDLC" ) && d.value != "").OrderByDescending(o => o.analyseTime);  //testweise ausgeblendet
                    messwertPatient = messwerte.Where(d => d.patientId == patId && (d.analyseCode == "LDL" || d.analyseCode == "LDLC" || d.analyseCode.StartsWith("LDL", StringComparison.OrdinalIgnoreCase)) && d.value != "").OrderByDescending(o => o.analyseTime);  //testweise aufgrund Workshop 25.01.2024 eingeblendet

                    // messwertPatient = messwerte.Where(d => d.patientId == patId && d.analyseCode.StartsWith("LDL", StringComparison.OrdinalIgnoreCase)  && d.value != "").OrderByDescending(o => o.analyseTime); //testweise eingeblendet
                    var messwertPatient2 = messwertPatient.ToList();
                    if (messwertPatient2.Count() > 0) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert1", messwertPatient2[0].value);
                    if (messwertPatient2.Count() > 1) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert2", messwertPatient2[1].value);
                    if (messwertPatient2.Count() > 2) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert3", messwertPatient2[2].value);
                    if (messwertPatient2.Count() > 3) ClassExcel.setValue("1. Datenerfassung", i, "LDL_Wert4", messwertPatient2[3].value);
                }

            }
        }

        private static void SetYesIfNotEmpty(string columnName, int excelRow, List<string> values)
        {
            var value = values.Any(x => !string.IsNullOrEmpty(x)) ? "Ja" : "";
            ClassExcel.setValue("1. Datenerfassung", excelRow, columnName, value);
        }


        //neu vom 18.11.2024:
        private static void SetYesNoEmpty(string columnName, int excelRow, List<string> values, Guid id)
        {
            var value = values.Contains("1") ? "Ja" : values.Contains("0") ? "Nein" : "";
            ClassExcel.setValue("1. Datenerfassung", excelRow, columnName, value);
        }

        private static void findMesswertSetExcelValue(string[] catalogName, string compareType, string excelColumnName, int excelRow, List<ClassData.Messwerte> messwerte, Guid patId, string valueType)
        {
            if (excelColumnName == "colAcr_Mika")
            {
            }

            if (ClassExcel.namesWithinWorkbook.Contains("," + excelColumnName + ","))   // named range exists in current workbook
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

                if (messwertPatient.Any())    //.OrderByDescending (o=>o.analyseTime).ThenByDescending(o=>o.analyseCode);
                {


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
            if (ClassExcel.namesWithinWorkbook.Contains("," + excelColumnName + ","))   // named range exists in current workbook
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


                ////testweise einkommentieren: 


                //if (messwertPatient.Any())
                //{
                //    // Die Liste wird nach dem neuesten Zeitpunkt der Analyse (analyseTime) sortiert.
                //    var latestMesswert = messwertPatient.OrderBy(o => o.analyseTime).FirstOrDefault();

                //    if (latestMesswert != null)
                //    {
                //        // Überprüfen, ob der Wert "YesNo" vorhanden ist.
                //        if (valueType == "YesNo")
                //        {
                //            // Prüfen, ob der Wert für "YesNo" im Zeitraum vorhanden ist.
                //            if (latestMesswert.value == "1") // Wenn der Wert "1" ist, dann als "Yes" definieren.
                //            {
                //                ClassExcel.setYes("1. Datenerfassung", excelRow, excelColumnName);
                //            }
                //            else if (latestMesswert.value == "0") // Wenn der Wert "0" ist, dann als "No" definieren.
                //            {
                //                ClassExcel.setNo("1. Datenerfassung", excelRow, excelColumnName);
                //            }
                //            else // Wenn kein gültiger Wert (z.B. leer oder etwas anderes) vorhanden ist, dann NULL ausgeben.
                //            {
                //                ClassExcel.setValue("1. Datenerfassung", excelRow, excelColumnName, null);
                //            }
                //        }

                //    }

                //    //Test Ende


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

