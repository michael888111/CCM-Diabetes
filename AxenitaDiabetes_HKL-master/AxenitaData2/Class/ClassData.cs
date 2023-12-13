using System;

namespace AxenitaData2.Class
{
         public class ClassData
         {
            public class Patient
            {
                public Guid patient_id { get; set; }
                public int patient_nr { get; set; }
            }
        public class medical_benefit
        {

            public Guid patient_id { get; set; }
            public string executing_mandator_short_name { get; set; }
        //    public DateTime treatment_date { get; set; }

           // public int patient_nr { get; set; }
        }

            public class Medis
            {
                public DateTime fromDate { get; set; }
                public string product_atc { get; set; }
                public Guid patient_id { get; set; }
            }
            public class Messwerte
            {
                public string analyseCode { get; set; }
                public Guid patientId { get; set; }
                public string value { get; set; }
                public int? patientNr { get; set; }
                public string catalogName { get; set; }
                public DateTime analyseTime { get; set; }
                public string unitName { get; set; }
            }
            public class CurrentPatient
            {
                public string databaseType { get; set; }

                public string standort { get; set; }
                public int currentYear { get; set; }
                public string Lastname { get; set; }
                public string Firstname { get; set; }
                public bool passive { get; set; }
                public DateTime? deceased { get; set; }
                public DateTime? birthdate { get; set; }
                public Guid patientId { get; set; }
                public int patientNr { get; set; }
                public string diagnoseCode { get; set; }
                public string gender { get; set; }
                public string Catalog { get; set; }
            public string ICPC2Diagnosis { get; set; }
            public Guid? DoctorInCharge { get; set; }
        }
        }

    }
