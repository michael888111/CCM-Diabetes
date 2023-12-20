using System;
using System.Collections.Generic;
using System.Linq;
using AxenitaData2.Class;

namespace AxenitaData_R16.Class
{
    public class ClassDiverseWerte
    {
        public static List<ClassData.Medis> GetMedis(int currentYear, Guid source_instance_id)
        {
            var therapyHist1 = from th1 in Data.DatabaseR16.GetHandle().therapy_history_entry.Where(d => d.source_instance_id == source_instance_id && 
                                                            d.product_atc != null)
                               select new ClassData.Medis
                               {
                                   fromDate = (DateTime)th1.intake_from,
                                   product_atc = th1.product_atc,
                                   patient_id = th1.patient_id
                               };

            var therapyHist2 = therapyHist1.Where(d => d.fromDate.Year == currentYear);
            return therapyHist2.ToList();
        }
        public static IQueryable<Data.patient_custom_information> GetHausarzt(Guid source_instance_id)
        {
             var patCust = Data.DatabaseR16.GetHandle().patient_custom_information
                .Where(d => d.source_instance_id == source_instance_id && d.label == "Hausarzt int");
         //   var patCust = Data.DatabaseR16.GetHandle().accounted_medical_benefit.Where(d => d.source_instance_id == source_instance_id);
            //return patCust;
            return patCust;

        }
        public static IQueryable<Data.invoice> GetLetzteBehandlung(Guid source_instance_id)
        {
            var invoice = Data.DatabaseR16.GetHandle().invoice.Where(d => d.source_instance_id == source_instance_id);
            return invoice;
        }
        public static IQueryable<Data.patient_insurance_reference> GetInsurance(Guid source_instance_id)
        {
            var patIns = Data.DatabaseR16.GetHandle().patient_insurance_reference.Where(d => d.source_instance_id == source_instance_id);
            return patIns;
        }
        public static IQueryable<Data.organization> GetOrganization(Guid source_instance_id)
        {
            var org = Data.DatabaseR16.GetHandle().organization.Where(d => d.source_instance_id == source_instance_id && d.company_name != "Suva");
            return org;
        }
        public static List<ClassData.Patient> GetAnzahlArztKontrollen(Guid source_instance_id, int currentYear)
        {
            var treatment = Data.DatabaseR16.GetHandle().treatment.Where(d => d.source_instance_id == source_instance_id && d.treatment_date.Year == currentYear);

            var accMedBenefit = from acc1 in Data.DatabaseR16.GetHandle().accounted_medical_benefit.Where(d => d.source_instance_id == source_instance_id && d.code == "00.0010")
                                join trD in treatment on acc1.treatment_id equals trD.treatment_id
                                select new ClassData.Patient 
                                {
                                    patient_id = (Guid)acc1.patient_id,
                                    patient_nr =  (int)acc1.patient_number
                                };
            return accMedBenefit.ToList();
        }
    }
}
