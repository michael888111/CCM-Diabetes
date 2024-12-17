using System;
using System.Collections.Generic;
using System.Linq;
using AxenitaData2.Class;


namespace AxenitaData_R18.Class
{
    public class ClassDiverseWerte
    {
        public static List<ClassData.Medis> GetMedis(int currentYear, Guid source_instance_id)
        {
            var therapyHist1 = from th1 in Data.DatabaseR18.GetHandle().therapy_history_entry.Where(d => d.source_instance_id == source_instance_id &&
                                                            d.product_atc != null) //&& d.product_atc != "A10BJ06" --> OZEMPIC und && d.product_atc != "A10BK01" = FORXIGA wieder reingenommen
                               select new ClassData.Medis
                               {
                                   fromDate = (DateTime)th1.intake_from,
                                   product_atc = th1.product_atc,
                                   patient_id = th1.patient_id
                               };

            var therapyHist2 = therapyHist1.Where(d => d.fromDate.Year == currentYear || d.fromDate.Year == currentYear - 1);
            // var therapyHist2 = therapyHist1.Where(d => d.fromDate.Year == currentYear );  //|| d.analyzation_time.Year == currentYear - 1))
            return therapyHist2.ToList();
        }

        //public static List<ClassData.Medis> GetMedis(int currentYear, Guid source_instance_id)
        //{
        //    var therapyHist1 = from th1 in Data.DatabaseR18.GetHandle().therapy_history_entry.Where(d => d.source_instance_id == source_instance_id &&
        //                                                    d.product_atc != null && d.product_atc != "A10BJ06" && d.product_atc != "A10BK01") //OZEMPIC und FORXIGA werden gem. ADR ad Diagnose rausgenommen
        //                       select new ClassData.Medis
        //                       {
        //                           fromDate = (DateTime)th1.intake_from,
        //                           product_atc = th1.product_atc,
        //                           patient_id = th1.patient_id
        //                       };

        //    var therapyHist2 = therapyHist1.Where(d => d.fromDate.Year == currentYear);
        //    return therapyHist2.ToList();
        //}

        //public static IQueryable<Data.patient_custom_information> GetHausarzt(Guid source_instance_id)
        public static IQueryable<PatientDoctorMapping> GetHausarzt(Guid source_instance_id)
        //public static List<ClassData.medical_benefit> GetHausarzt(int patient_id, Guid source_instance_id)
        {
            // var patCust = Data.DatabaseR18.GetHandle().patient_custom_information.Where(d => d.source_instance_id == source_instance_id && d.label == "Hausarzt int");
            //  var patCust = Data.DatabaseR18.GetHandle().patient_custom_information.Where(d => d.source_instance_id == source_instance_id && (d.label == "Hausarzt int" || d.label == "Intern"));
            // var patCust = Data.DatabaseR18.GetHandle().medical_benefit.Where(d => d.source_instance_id == source_instance_id);


            var patcusts = (from pc in Data.DatabaseR18.GetHandle().medical_benefit
                            where pc.source_instance_id == source_instance_id
                            group pc by new { pc.source_instance_id, pc.patient_id, pc.executing_mandator_short_name } into pcgroup
                            select new PatientDoctorMapping
                            {
                                PatientDoctor = new PatientDoctor
                                {
                                    DoctorShortname = pcgroup.Key.executing_mandator_short_name,
                                    Patient = pcgroup.Key.patient_id,
                                    SourceInstanceId = pcgroup.Key.source_instance_id
                                },
                                MaxTreatementDate = pcgroup.Max(p => p.treatment_date)
                            }).Distinct();

            return patcusts;

            //var patCust = from patCust2 in Data.DatabaseR18.GetHandle()
            //              .medical_benefit
            //              .GroupBy(m => new { m.patient_id, m.executing_mandator_short_name, m.source_instance_id, })

            //              .Where(d => d.source_instance_id == source_instance_id)
            //              select new Data.medical_benefit
            //              {
            //                  patient_id = patCust2.patient_id,
            //                  executing_mandator_short_name = patCust2.executing_mandator_short_name
            //                  //patCust2.treatment_date
            //              };

            //var patCustNeu = patCust;

            //// return patCustNeu.ToList();
            //return patCustNeu;

        }

        public static List<Data.mandator> GetAllDoctors(Guid source_instance_id)
        {
            var doctors = (from pc in Data.DatabaseR18.GetHandle().mandator
                           where pc.source_instance_id == source_instance_id
                           select pc)
                           .ToList();
            return doctors;
        }

        public static IQueryable<Data.invoice> GetLetzteBehandlung(Guid source_instance_id)
        {
            var invoice = Data.DatabaseR18.GetHandle().invoice.Where(d => d.source_instance_id == source_instance_id);
            return invoice;
        }
        public static IQueryable<Data.patient_insurance_reference> GetInsurance(Guid source_instance_id)
        {
            //testweise ausgeblendet:
            //  var patIns = Data.DatabaseR18.GetHandle().patient_insurance_reference.Where(d => d.source_instance_id == source_instance_id );
            //testweise eingeblendet:
            var patIns = Data.DatabaseR18.GetHandle().patient_insurance_reference.Where(d => d.source_instance_id == source_instance_id 
            && d.health_insurance_law.StartsWith("KVG") // Selektion gem. Reto nur via KVG - nicht VVG || d.health_insurance_law.StartsWith("VVG")
            
            );
            return patIns;
        }
        public static IQueryable<Data.organization> GetOrganization(Guid source_instance_id)
        {
            var org = Data.DatabaseR18.GetHandle().organization.Where(d => d.source_instance_id == source_instance_id && d.company_name != "Suva");
            return org;
        }
        public static List<ClassData.Patient> GetAnzahlArztKontrollen(Guid source_instance_id, int currentYear)
        {
            var treatment = Data.DatabaseR18.GetHandle().treatment.Where(d => d.source_instance_id == source_instance_id && d.treatment_date.Year == currentYear);

          //  var accMedBenefit = from acc1 in Data.DatabaseR18.GetHandle().accounted_medical_benefit.Where(d => d.source_instance_id == source_instance_id && d.code == "00.0010")
               var accMedBenefit = from acc1 in Data.DatabaseR18.GetHandle().medical_benefit.Where(d => d.source_instance_id == source_instance_id && d.code == "00.0010")

                                   join trD in treatment on acc1.treatment_id equals trD.treatment_id
                                select new ClassData.Patient
                                {
                                    patient_id = (Guid)acc1.patient_id,
                                    patient_nr = (int)acc1.patient_number
                                };
            return accMedBenefit.ToList();
        }
    }
}
