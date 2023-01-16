using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AxenitaData_R18.Class
{
    public class PatientDoctorMapping
    {
        public PatientDoctor PatientDoctor { get; set; }

        public DateTime? MaxTreatementDate { get; set; }
    }

    public class PatientDoctor
    {
        public Guid? Patient { get; set; }

        public string DoctorShortname { get; set; }

        public Guid SourceInstanceId { get; set; }
        public DateTime? TreatmentDate { get; internal set; }
    }
}
