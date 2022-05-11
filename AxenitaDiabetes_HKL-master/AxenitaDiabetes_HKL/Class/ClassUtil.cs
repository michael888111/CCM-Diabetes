using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AxenitaDiabetes_HKL.Class
{
    class ClassUtil
    {
        static public int getNumber(object inValue)
        {
            try
            {
                var i = Convert.ToInt32(inValue);
                return i;
            }
            catch (Exception)
            {
                return 0;
            }
        }
    }
}
