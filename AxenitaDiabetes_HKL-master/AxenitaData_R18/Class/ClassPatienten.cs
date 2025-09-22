using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using AxenitaData2.Class;

namespace AxenitaData_R18.Class
{
    public class ClassPatienten
    {
        public static List<ClassData.CurrentPatient> GetDiabetesPatienten(string standort, string databaseType, Guid source_instance_id, int currentYear)
        {
            {
                var patientsWithDiabetesDiagnosis = GetDiabetesICPC2(standort, databaseType, source_instance_id, currentYear);

                    //in Absprache mit Reto so einfügen
                DateTime startDate = new DateTime(currentYear - 1, 12, 31);
                DateTime endDate = new DateTime(currentYear + 1, 1, 1);

                //testweise im Auftrag Adrians eingefügt um den Behandlungszeitraum einzugrenten - max. 3 Jahre vor dem aktuellen Jahr sollte die letzte Behandlung stattgefunden haben:
                DateTime maxTime = new DateTime(currentYear - 3, 12, 31);

                var all_diabetes_patient_guids = patientsWithDiabetesDiagnosis.Select(p => p.PatientId);

                //testweise ausblenden Beginn:
                //var diabetes_patients = Data.DatabaseR18.GetHandle().patient.
                //    Where(d =>
                //    d.source_instance_id == source_instance_id && all_diabetes_patient_guids.Contains(d.contact_id)
                //    );
                //testweise ausblenden Ende

                //testweise reinnehmen Beginn: 
                var diabetes_patients = Data.DatabaseR18.GetHandle().patient
                    .Where(d =>
                    d.source_instance_id == source_instance_id &&
                    d.deceased_date == null
                    );
                //testweise reinnehmen Ende

                var persons = Data.DatabaseR18.GetHandle().person.
                    Where(d => d.source_instance_id == source_instance_id);

                var all_medis_taken = AxenitaData_R18.Class.ClassDiverseWerte.GetMedis(currentYear, source_instance_id);
                // var therapyHist3 = therapyHist2.Where(d => d.product_atc.StartsWith("A10A") || d.product_atc.StartsWith("A10B"));
                //patients_with_icpc2_diagnosis.where(d => d.decease != 1); //Verstorbene aus Feld "decease" mit 1 sollen nicht aufgeführt werden



                var patients_with_icpc2_diagnosis =
                    from dp in diabetes_patients.ToList()
                    join contact in persons.ToList() on dp.contact_id equals contact.contact_id
                    join dia in patientsWithDiabetesDiagnosis on dp.contact_id equals dia.PatientId

                    //testweise einfügen:
                                      
                   join dia2 in Data.DatabaseR18.GetHandle().treatment.Where(t => t.source_instance_id == source_instance_id && t.treatment_date > maxTime) on dp.contact_id equals dia2.patient_id

                    select new ClassData.CurrentPatient
                    {
                        databaseType = databaseType,
                        patientId = dp.contact_id,
                        patientNr = (int)dp.patient_no,
                        deceased = dp.deceased_date,
                        currentYear = currentYear,
                        standort = standort,
                        ICPC2Diagnosis = dia.Code,
                        birthdate = contact.birthdate,
                        gender = contact.gender,
                        Lastname = contact.lastname,
                        Firstname = contact.firstname,
                        Catalog = "ICPC2",
                        DoctorInCharge = dp.main_mandator_id
                    };


                //testweise ausblenden Ende

                //var zwischenresult = patients_with_icpc2_diagnosis.ToList();

                // Medis
                /*var th1 = from th in all_medis_taken //von therapyHist3 auf therapyHist2 umgewandelt, da wir die A10A und A10B nicht mehr abbilden sollen
                          join patient in diabetes_patients on th.patient_id equals patient.contact_id
                           join person2 in contacts on th.patient_id equals person2.contact_id
                           select new ClassData.CurrentPatient
                           {
                               databaseType = databaseType,
                               patientId = (Guid)th.patient_id,
                               patientNr = (int)patient.patient_no,
                               birthdate = person2.birthdate,
                               deceased = patient.deceased_date,
                               currentYear = currentYear,
                               standort = standort,
                               gender = person2.gender,
                               diagnoseCode = th.product_atc,
                               Lastname = person2.lastname,
                               Firstname = person2.firstname 
                               //passive = person2.passive ... wo ist das jetzt??
                           };*/

                //var test0 = therapyHist3.ToList();
                //var xx = test0.Where(d => d.patient_id == null).ToList();
                //var test1 = th1.ToList();    // --> error

                var invDia1 = Data.DatabaseR18.GetHandle().invoice_data_diagnosis.
                    Where(d => d.source_instance_id == source_instance_id &&
                //        (d.code == "F1" || d.code == "t90" || d.code == "t89" ));   //in Abprache mit Reto und Adrian raus - nur noch Tessiner Code F1
                (d.code == "F1"));

                // Diagnose
                var patients_with_tc_diagnosis = from inv in Data.DatabaseR18.GetHandle().invoice.Where(d => d.source_instance_id == source_instance_id && d.treatment_from_datetime > startDate && d.treatment_to_datetime < endDate)
                           join invDia in invDia1 on inv.invoice_id equals invDia.invoice_id
                             //join patient2 in Data.DatabaseR18.GetHandle().patient.Where(p => p.source_instance_id == source_instance_id) on inv.patient_id equals patient2.contact_id //testweise ausblenden
                           join patient2 in Data.DatabaseR18.GetHandle().patient.Where(p => p.source_instance_id == source_instance_id && p.deceased_date == null) on inv.patient_id equals patient2.contact_id  //testweise einblenden

                           join person2 in persons on inv.patient_id equals person2.contact_id
                           select new ClassData.CurrentPatient
                           {
                               databaseType = databaseType,
                               patientId = (Guid)inv.patient_id,
                               patientNr = (int)inv.patient_number,
                               birthdate = inv.patient_birthdate,
                               deceased = (DateTime)patient2.deceased_date,
                               currentYear = currentYear,
                               standort = standort,
                               gender = person2.gender,
                               diagnoseCode = invDia.code,
                               Lastname = inv.patient_lastname,
                               Firstname = inv.patient_firstname,
                               Catalog = "tc",
                               DoctorInCharge = patient2.main_mandator_id
                           };

                var res1 = patients_with_icpc2_diagnosis.Concat(patients_with_tc_diagnosis);
                // make unique
                List<ClassData.CurrentPatient> patienten2 = res1.ToList()
                    .GroupBy(p => p.patientNr)
                    .Select(g => g.First())
                    .OrderBy(o => o.Lastname).ThenBy (o=>o.Firstname).ToList();

                //var hpo = patienten2.Where(d => d.Lastname.StartsWith("A") );
                //patienten2 = hpo.ToList();
                var tc = patients_with_tc_diagnosis.ToList();
                var icpc = patients_with_icpc2_diagnosis.ToList();

                for (int i = 0; i < patienten2.Count(); i++)   // merge diagnose codes
                {
                    patienten2[i].diagnoseCode = GetDiagnose(patienten2[i].patientNr, tc, "tc");
                    patienten2[i].ICPC2Diagnosis = GetDiagnose(patienten2[i].patientNr, icpc, "icpc");
                }

                return patienten2;
            }
        }

        //ab hier die neue ICPC2-Diagnose einfügen: 

        public static List<PatientDiagnosis> GetDiabetesICPC2(string standort, string databaseType, Guid source_instance_id, int currentYear)
        {
            List<string> diabetes_codes = new List<string> { "T89", "T90" };
            var diabetes_entries = Data.DatabaseR18.GetHandle().patient_diagnosis                
                .Where(p => !p.deleted)
                .Where(p => p.source_instance_id == source_instance_id)
                //testweise eingefügt:
                .Where(p => p.patient_diagnosis_list_type == "DIAGNOSIS")
                //Test Ende            
                .Join(Data.DatabaseR18.GetHandle().contact.Where(c => !c.passive && c.source_instance_id == source_instance_id), pd => pd.patient_id, c => c.id,
                (pd, c) => pd)                         
                .Join(Data.DatabaseR18.GetHandle().patient_diagnosis_entry
                    .Where(pd => pd.catalog_nature =="ICPC2" && pd.source_instance_id == source_instance_id
                        && diabetes_codes.Contains(pd.code)),
                p => p.patient_diagnosis_id, pd => pd.patient_diagnosis_id, (p, pd) => new PatientDiagnosis{ 
                    PatientId = (Guid)p.patient_id,
                    Code = pd.code,
                    Catalogue = pd.catalog_nature
                }).ToList();

            return diabetes_entries;
        }

        //HKL Beginn
        public static List<ClassData.CurrentPatient> GetHKLPatienten(string standort, string databaseType, Guid source_instance_id, int currentYear)
        {
            {
                var invDia1 = Data.DatabaseR18.GetHandle().invoice_data_diagnosis.Where(d => d.source_instance_id == source_instance_id && (d.code == "A1" || d.code == "A2" || d.code == "A3" ||
                               d.code == "A4" || d.code == "A5" || d.code == "L1" || d.code == "L3"));   // sorry test .. muss in selber DB sein ...
                DateTime startDate = new DateTime(currentYear - 1, 12, 31);
                DateTime endDate = new DateTime(currentYear + 1, 1, 1);
                var patient1 = Data.DatabaseR18.GetHandle().patient.Where(d => d.source_instance_id == source_instance_id);
                var person1 = Data.DatabaseR18.GetHandle().person.Where(d => d.source_instance_id == source_instance_id);

                var inv1 = from inv in Data.DatabaseR18.GetHandle().invoice.Where(d => d.source_instance_id == source_instance_id && d.treatment_from_datetime > startDate && d.treatment_to_datetime < endDate)
                           join invDia in invDia1 on inv.invoice_id equals invDia.invoice_id
                           join patient2 in patient1 on inv.patient_id equals patient2.contact_id
                           join person2 in person1 on inv.patient_id equals person2.contact_id
                           select new ClassData.CurrentPatient
                           {
                               databaseType = databaseType,
                               patientId = (Guid)inv.patient_id,
                               patientNr = (int)inv.patient_number,
                               birthdate = inv.patient_birthdate,
                               deceased = (DateTime)patient2.deceased_date,
                               currentYear = currentYear,
                               standort = standort,
                               gender = person2.gender,
                               diagnoseCode = invDia.code,
                               Lastname = inv.patient_lastname,
                               Firstname = inv.patient_firstname
                               //passive = person2.passive ... wo ist das jetzt??
                           };

                List<ClassData.CurrentPatient> patienten2 = inv1.ToList()
                    .GroupBy(p => p.patientNr)
                    .Select(g => g.First())
                    .OrderBy(o => o.Lastname).ToList();

                //var hpo = patienten2.Where(d => d.Lastname.StartsWith("A") || d.Lastname.StartsWith("B"));
                //patienten2 = hpo.ToList();
                
                var inv1a = inv1.ToList();
                for (int i = 0; i < patienten2.Count(); i++)   // merge diagnose codes
                {
                    patienten2[i].diagnoseCode = GetDiagnose(patienten2[i].patientNr, inv1a, "");
                }

                return patienten2;

            }


        }
        private static string GetDiagnose(int patientNr, List<ClassData.CurrentPatient> allePatienten, string type)
        {
            string collectDiagnose = "";
            var pat1 = allePatienten.Where(d => d.patientNr == patientNr)
                .OrderBy(o => o.diagnoseCode).ToList();
            for (int i = 0; i < pat1.Count(); i++)
            {
                if (type == "tc")
                {
                    if (!collectDiagnose.Contains(pat1[i].diagnoseCode))
                    {
                        collectDiagnose = collectDiagnose + " " + pat1[i].diagnoseCode;
                    }
                }
                else
                {
                    if (!collectDiagnose.Contains(pat1[i].ICPC2Diagnosis))
                    {
                        collectDiagnose = collectDiagnose + " " + pat1[i].ICPC2Diagnosis;
                    }
                }
            }
            return collectDiagnose;
        }
    }

    public class PatientDiagnosis
    {
        public Guid PatientId { get; set; }

        public string Code { get; set; }

        public string Catalogue { get; set; }
    }
}
