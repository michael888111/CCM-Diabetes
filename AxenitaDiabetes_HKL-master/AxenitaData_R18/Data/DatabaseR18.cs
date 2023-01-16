using System;
using System.Data.Entity.Validation;
using System.Diagnostics;
using System.Linq;
using System.Windows; // test hpo

namespace AxenitaData_R18.Data
{
    public class DatabaseR18
    {
        private static AxenitaReportProdR18Entities1 axenitaAdmin;

        public static AxenitaReportProdR18Entities1 GetHandle()
        {
            if (axenitaAdmin == null)
            {
                axenitaAdmin = new AxenitaReportProdR18Entities1();
                axenitaAdmin.Database.CommandTimeout = 0;
                axenitaAdmin.Database.Log = s => Trace.WriteLine(s);
            }
            return axenitaAdmin;
        }

        public static Boolean ValidateAndSaveChanges()
        {
            // find changes  (t210..)  .. und Zeichnung1 anpassen
            var changes = from e in GetHandle().ChangeTracker.Entries()
                          where e.State != System.Data.Entity.EntityState.Unchanged
                          select e;

            foreach (var change in changes)
            {
                /*
                if (change.GetType().BaseType.Name == "t200Table")
                {
                    var item = change.Entity;
                    var t200 = (t200Table)item;
                    if (t200.TablePrimaryKey.ToString() == "")
                    {
                        MessageBox.Show("Bitte primary Key hinzufügen");
                        return false;
                    }
                }
                if (change.State == System.Data.Entity.EntityState.Added)
                {
                    // Log Added
                }
                else if (change.State == System.Data.Entity.EntityState.Modified)
                //else if (change.State == 0)
                {
                    // Log Modified
                    /*
                    var item = change.Entity;
                    if (item.GetType().BaseType.Name == "t210Positionen")
                    {
                        var t210 = (t210Positionen)item;
                        t210.Zeichnung1 = formatZeichnung(t210.Zeichnung2);
                    }
                    */  /*
                }
                else if (change.State == System.Data.Entity.EntityState.Deleted)
                {
                    // log deleted
                }
                */
            }
            try
            {
                GetHandle().SaveChanges();
            }
            catch (DbEntityValidationException dbEx)
            {
                foreach (var validationErrors in dbEx.EntityValidationErrors)
                {
                    foreach (var validationError in validationErrors.ValidationErrors)
                    {
                        MessageBox.Show(validationError.PropertyName + " : " + validationError.ErrorMessage);
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return false;
            }
            return true;
        }


    }
}
