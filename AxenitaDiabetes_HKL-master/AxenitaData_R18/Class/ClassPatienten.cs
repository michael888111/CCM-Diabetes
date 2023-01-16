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
                var invDia1 = Data.DatabaseR18.GetHandle().invoice_data_diagnosis.
                    Where(d => d.source_instance_id == source_instance_id &&
                        (d.code == "F1" || d.code == "t90" || d.code == "t89" ));       //todo: hier evtl. weiter einschränken, weil möglicherweise zu viele Patienten ausgspuckt werden -- s. auch Oerlikon --T89 wurde nun nachträglich eingefügt
                DateTime startDate = new DateTime(currentYear - 1, 12, 31);
                DateTime endDate = new DateTime(currentYear + 1, 1, 1);
                var patient1 = Data.DatabaseR18.GetHandle().patient.
                    Where(d => d.source_instance_id == source_instance_id);
                var person1 = Data.DatabaseR18.GetHandle().person.
                    Where(d => d.source_instance_id == source_instance_id);

                var therapyHist2 = AxenitaData_R18.Class.ClassDiverseWerte.GetMedis(currentYear, source_instance_id);
                var therapyHist3 = therapyHist2.Where(d => d.product_atc.StartsWith("A10A") || d.product_atc.StartsWith("A10B"));

                // Medis
                var th1 = from th in therapyHist3
                           join patient2 in patient1 on th.patient_id equals patient2.contact_id
                           join person2 in person1 on th.patient_id equals person2.contact_id
                           select new ClassData.CurrentPatient
                           {
                               databaseType = databaseType,
                               patientId = (Guid)th.patient_id,
                               patientNr = (int)patient2.patient_no,
                               birthdate = person2.birthdate,
                               deceased = patient2.deceased_date,
                               currentYear = currentYear,
                               standort = standort,
                               gender = person2.gender,
                               diagnoseCode = th.product_atc,
                               Lastname = person2.lastname,
                               Firstname = person2.firstname 
                               //passive = person2.passive ... wo ist das jetzt??
                           };

                //var test0 = therapyHist3.ToList();
                //var xx = test0.Where(d => d.patient_id == null).ToList();
                //var test1 = th1.ToList();    // --> error

                // Diagnose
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
               // var test2 = inv1.ToList();

                var res1 = th1.Concat(inv1);
                // make unique
                List<ClassData.CurrentPatient> patienten2 = res1.ToList()
                    .GroupBy(p => p.patientNr)
                    .Select(g => g.First())
                    .OrderBy(o => o.Lastname).ThenBy (o=>o.Firstname).ToList();

                //var hpo = patienten2.Where(d => d.Lastname.StartsWith("A") );
                //patienten2 = hpo.ToList();
                var inv1a = inv1.ToList();
                var th1a = th1.ToList();
                for (int i = 0; i < patienten2.Count(); i++)   // merge diagnose codes
                {
                    patienten2[i].diagnoseCode = GetDiagnose(patienten2[i].patientNr, inv1a);
                    patienten2[i].diagnoseCode = patienten2[i].diagnoseCode + GetDiagnose(patienten2[i].patientNr, th1a);
                }

                return patienten2;
            }
        }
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
                    patienten2[i].diagnoseCode = GetDiagnose(patienten2[i].patientNr, inv1a);
                }

                return patienten2;

            }


        }
        private static string GetDiagnose(int patientNr, List<ClassData.CurrentPatient> allePatienten)
        {
            string collectDiagnose = "";
            var pat1 = allePatienten.Where(d => d.patientNr == patientNr).OrderBy(o => o.diagnoseCode).ToList();
            for (int i = 0; i < pat1.Count(); i++)
            {
                if (!collectDiagnose.EndsWith(pat1[i].diagnoseCode))
                {
                    collectDiagnose = collectDiagnose + " " + pat1[i].diagnoseCode;
                }
            }
            return collectDiagnose;
        }
    }
}
