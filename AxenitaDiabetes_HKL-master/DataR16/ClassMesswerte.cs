using System;
using System.Linq;
using AxenitaDiabetes_HKL.DataR16;
using AxenitaDiabetes_HKL.Class;
using System.Collections.Generic;

namespace DataR16
{
    public class ClassMesswerte
    {
        public static List<ClassData.Messwerte> GetMesswerteLetzten2Jahre(string standort, int currentYear, List<ClassData.CurrentPatient> patientenListe, Guid source_instance_id)
        {
            var messwerte = from tr1 in DatabaseR16.GetHandle().treatment_indication.Where(d => d.source_instance_id == source_instance_id &&
                (d.analyzation_time.Year == currentYear || d.analyzation_time.Year == currentYear - 1))
                            join trD in DatabaseR16.GetHandle().treatment_indication_item on tr1.indication_id equals trD.indication_id
                            select new ClassData.Messwerte
                            {
                                analyseCode = trD.catalog_item_analysis_code,
                                patientId = tr1.patient_id,
                                value = trD.value_as_text,
                                catalogName = trD.catalog_item_name,
                                analyseTime = tr1.analyzation_time
                            };
            return messwerte.ToList();
        }
    }
}
