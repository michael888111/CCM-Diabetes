using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using AxenitaData2.Class;

namespace AxenitaData_R18.Class
{
    public class ClassMesswerte
    {
        public static List<ClassData.Messwerte> GetMesswerteLetzten2Jahre(int currentYear, Guid source_instance_id)
        {
            var messwerte = from tr1 in Data.DatabaseR18.GetHandle().treatment_indication.Where(d => d.source_instance_id == source_instance_id &&
                (d.analyzation_time.Year == currentYear || d.analyzation_time.Year == currentYear - 1))
                            join trD in Data.DatabaseR18.GetHandle().treatment_indication_item
                                .Where(t => t.source_instance_id == source_instance_id) on tr1.indication_id equals trD.indication_id
                            select new ClassData.Messwerte
                            {
                                analyseCode = trD.catalog_item_analysis_code,
                                patientId = tr1.patient_id,
                                value = trD.value_as_text,
                                catalogName = trD.catalog_item_name,  //falls wir labaratory_item hier einfügen muss darauf geändert werden
                                analyseTime = tr1.analyzation_time,
                                unitName = trD.catalog_item_unit_name
                            };
            return messwerte.ToList();
        }
        public static List<ClassData.Messwerte> GetMesswerteLetztesJahr(int currentYear, Guid source_instance_id)
        {
            var messwerte = from tr1 in Data.DatabaseR18.GetHandle().treatment_indication.Where(d => d.source_instance_id == source_instance_id &&
                            (d.analyzation_time.Year == currentYear))
                            join trItem in Data.DatabaseR18.GetHandle().treatment_indication_item
                                .Where(t => t.source_instance_id == source_instance_id) on tr1.indication_id equals trItem.indication_id
                            select new ClassData.Messwerte
                            {
                                analyseCode = trItem.catalog_item_analysis_code,
                                patientId = tr1.patient_id,
                                value = trItem.value_as_text,
                                catalogName = trItem.catalog_item_name,   //falls wir labaratory_item hier einfügen muss darauf geändert werden
                                analyseTime = tr1.analyzation_time,
                                unitName = trItem.catalog_item_unit_name 
                            };
            //var hpo = messwerte.ToList();
            return messwerte.ToList();
        }
    }
}
