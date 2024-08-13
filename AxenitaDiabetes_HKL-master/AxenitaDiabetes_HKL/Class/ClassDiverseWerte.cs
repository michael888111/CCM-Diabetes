using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using AxenitaData_R16.Class;
using AxenitaData_R18.Class;
using AxenitaData2.Class;
using AxenitaDiabetes_HKL.ViewModel;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassDiverseWerte
    {
        public static void GetSetLetzteBehandlung(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetLetzteBehandlung");
            if (dbType == "R16")
            {
                var invoices = AxenitaData_R16.Class.ClassDiverseWerte.GetLetzteBehandlung(source_instance_id);
                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var invPatient = invoices.Where(invoice => invoice.patient_id == patId) //=> math. Fkt.: wenn eine Invoice die pat.ID hat -> dann ist es gut
                        .OrderByDescending(o => o.treatment_to_datetime)
                        .FirstOrDefault(); //wenn es keine passenden Werte gibt, gib null zurück
                    if (invPatient != null)  //Any ist eine Vereinfachung von grösser-gleich bzw. kleiner-gleich -->prüft ab ob es einen Wert gefunden hat
                    {
                        ClassExcel.setValueDate2("1. Datenerfassung", i, "colLetzteBehandlung", invPatient.treatment_to_datetime);
                    }
                }
            }
            else if (dbType == "R18")
            {
                var invoice = AxenitaData_R18.Class.ClassDiverseWerte.GetLetzteBehandlung(source_instance_id);
                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var invPatient = invoice.Where(d => d.patient_id == patId).OrderByDescending(o => o.treatment_to_datetime);
                    if (invPatient.Any())
                    {
                        ClassExcel.setValueDate2("1. Datenerfassung", i, "colLetzteBehandlung", invPatient.First().treatment_to_datetime);
                    }
                }

            }
             else
            {
                var invoice = AxenitaData_R15.Class.ClassDiverseWerte.GetLetzteBehandlung(source_instance_id);
                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var invPatient = invoice.Where(d => d.patient_id == patId).OrderByDescending(o => o.treatment_to_datetime);
                    if (invPatient.Any())
                    {
                        ClassExcel.setValueDate2("1. Datenerfassung", i, "colLetzteBehandlung", invPatient.First().treatment_to_datetime);
                    }
                }

            }
        }
        public static void GetSetHausarzt(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetHausarzt");
            if (dbType == "R16")
            {
                var patCust = AxenitaData_R16.Class.ClassDiverseWerte.GetHausarzt(source_instance_id);

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var patDetail = patCust.Where(d => d.patient_id == patId);
                       
                    if (patDetail.Any())
                    {
                      //    if (patDetail.First().value.Length > 2)
                      //   {
                      //     ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().value.Substring(0, 3));
                      //  }

                       //ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().executing_mandator_short_name);
                    }
                }
            }
            else if (dbType == "R18")
            {
                var patCust = AxenitaData_R18.Class.ClassDiverseWerte.GetHausarzt(source_instance_id)
                    .OrderByDescending(p => p.MaxTreatementDate).ToList();

                var all_doctors = AxenitaData_R18.Class.ClassDiverseWerte.GetAllDoctors(source_instance_id);

                // var patDetail = from patIns1 in patIns.Where(d => d.patient_id == patId)

                //   var summary2 = from gg in patCust
                // order gg by treatment_date 

                //var d = summary2.ToList();

                int i = 0;
                 foreach(var patient in patientenListe)
                {
                    //var count_entries = patCust.Count(p => p.PatientDoctor.Patient == patient.patientId);
                    //if(count_entries > 1)
                    //{
                    //    Console.WriteLine();
                    //}
                    //colArztFall
                    var shortcode = patCust.FirstOrDefault(p => p.PatientDoctor.Patient == patient.patientId);
                    var doctorInCharge_shortcode = all_doctors.FirstOrDefault(d => d.id == patient.DoctorInCharge)
                        ?.short_name ?? string.Empty;

                    if (shortcode != null)
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colArzt", shortcode.PatientDoctor.DoctorShortname);
                    }
                    else
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colArzt",string.Empty);
                    }

                    ClassExcel.setValue("1. Datenerfassung", i, "colArztFall", doctorInCharge_shortcode);
                    i++;
                }

                //for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                //{
                //    var patId = patientenListe[i].patientId;
                //    // var patDetail = from patCust.Where(d => d.patient_id == patId); //--.OrderByDescending(o => o.treatment_date);
                //    var patDetail = from patCust1 in patCust.Where(d => d.patient_id == patId)
                //                select new
                //              {
                //                    patCust1.patient_id,
                //                 patCust1.executing_mandator_short_name
                //              };

                //    if (patDetail.Any())
                //        // if (patDetail != null)
                //       // if (patDetail.First().executing_mandator_short_name.Length = 2)
                //        {
                //        //if (patDetail.First().value.Length > 2)
                //         // if  (patDetail.First().value.Length > 2)
                //      //  {
                //        //      ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().value.Substring(0, 3));
                //         // }
                //       // if (patDetail.First().executing_mandator_short_name.Length > 2)
                //       // {
                //            ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().executing_mandator_short_name);
                //        //}
                //    }
                //}
            }
            else
            {
                var patCust = AxenitaData_R15.Class.ClassDiverseWerte.GetHausarzt(source_instance_id);

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var patDetail = patCust.Where(d => d.patient_id == patId);
                    if (patDetail.Any())
                    {
                        if (patDetail.First().value.Length > 2)
                        {
                            ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().value.Substring(0, 3));
                        }

                        //ClassExcel.setValue("1. Datenerfassung", i, "colArzt", patDetail.First().executing_mandator_short_name);
                    }
                }
            }

        }
        public static void GetSetKrankenkasse(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetKrankenkasse");
            if (dbType == "R16")
            {
                var patIns = AxenitaData_R16.Class.ClassDiverseWerte.GetInsurance(source_instance_id);
                var org = AxenitaData_R16.Class.ClassDiverseWerte.GetOrganization(source_instance_id);

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var patDetail = from patIns1 in patIns.Where(d => d.patient_id == patId)
                                    join org1 in org on patIns1.guarantor_id equals org1.contact_id
                                    select new
                                    {
                                        org1.company_name,
                                        patIns1.valid_from
                                    };
                    if (patDetail.OrderByDescending(o => o.valid_from).Any())
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colKrankenkasse", patDetail.First().company_name);
                    }
                }
            }
            else if (dbType == "R18")
            {
                var patIns = AxenitaData_R18.Class.ClassDiverseWerte.GetInsurance(source_instance_id).ToList();
                var org = AxenitaData_R18.Class.ClassDiverseWerte.GetOrganization(source_instance_id).ToList();

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var patDetail = from patIns1 in patIns.Where(d => d.patient_id == patId)
                                    join org1 in org on patIns1.guarantor_id equals org1.contact_id
                                    select new
                                    {
                                        org1.company_name,
                                        patIns1.valid_from
                                    };
                    // if (patDetail.OrderByDescending(o => o.valid_from).Any())
                    if (patDetail.Any())
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colKrankenkasse", patDetail.First().company_name);
                    }
                }

            }
            else
            {
                var patIns = AxenitaData_R15.Class.ClassDiverseWerte.GetInsurance(source_instance_id);
                var org = AxenitaData_R15.Class.ClassDiverseWerte.GetOrganization(source_instance_id);

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patId = patientenListe[i].patientId;
                    var patDetail = from patIns1 in patIns.Where(d => d.patient_id == patId)
                                    join org1 in org on patIns1.guarantor_id equals org1.organization_id
                                    select new
                                    {
                                        org1.company_name,
                                        patIns1.valid_from
                                    };
                   if (patDetail.OrderByDescending(o => o.valid_from).Any())
                  {
                        ClassExcel.setValue("1. Datenerfassung", i, "colKrankenkasse", patDetail.First().company_name);
                    }
                }

            }
        }
        public static void GetSetArztKontrollen(string dbType, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            ClassPointer.w100.UpdateLabelContent("GetSetArztKontrollen");
            if (dbType == "R16")
            {
                var accMedBenefit = AxenitaData_R16.Class.ClassDiverseWerte.GetAnzahlArztKontrollen(source_instance_id, currentYear);

                var summary = from order in accMedBenefit
                              group order by order.patient_nr into g
                              select new
                              {
                                  PatientNr = g.FirstOrDefault().patient_nr,
                                  Total = g.Count()
                              };
                var s1 = summary.ToList();

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patNr = patientenListe[i].patientNr;
                    var patient2 = s1.Where(d => d.PatientNr == patNr).ToList();
                    if (patient2.Any())
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colAnzahl_Kontrollen_Arzt", patient2.First().Total.ToString());
                    }
                }
        }
            else if (dbType == "R18")
            {
                var accMedBenefit = AxenitaData_R18.Class.ClassDiverseWerte.GetAnzahlArztKontrollen(source_instance_id, currentYear);

                var summary = from order in accMedBenefit
                              group order by order.patient_nr into g
                              select new
                              {
                                  PatientNr = g.FirstOrDefault().patient_nr,
                                  Total = g.Count()
                              };
                var s1 = summary.ToList();

                //vorläufig diese Funktion abschalten
                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patNr = patientenListe[i].patientNr;
                    var patient2 = s1.Where(d => d.PatientNr == patNr).ToList();
                    if (patient2.Any())
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colAnzahl_Kontrollen_Arzt", patient2.First().Total.ToString());
                    }
                }
            }
            else
            {
                var accMedBenefit = AxenitaData_R15.Class.ClassDiverseWerte.GetAnzahlArztKontrollen(source_instance_id, currentYear);

                var summary = from order in accMedBenefit
                              group order by order.patient_nr into g
                              select new
                              {
                                  PatientNr = g.FirstOrDefault().patient_nr,
                                  Total = g.Count()
                              };
                var s1 = summary.ToList();

                for (int i = 0; i < patientenListe.Count; i++)   // patienten loop
                {
                    var patNr = patientenListe[i].patientNr;
                    var patient2 = s1.Where(d => d.PatientNr == patNr).ToList();
                    if (patient2.Any())
                    {
                        ClassExcel.setValue("1. Datenerfassung", i, "colAnzahl_Kontrollen_Arzt", patient2.First().Total.ToString());
                    }
                }
            }
        }
    }
}
