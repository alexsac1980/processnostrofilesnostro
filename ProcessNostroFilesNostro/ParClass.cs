using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ProcessNostroFilesNostro
{
    class FieldParameters 
    {
      public  int fId;
      public  string fName;
      public  string fType;
      public  string fHebName;
        //public FieldParameters(int fid, string fname, string ftype, string fhebname)
        // {
        //     fId = fid;
        //     fName = fname;
        //     fType = ftype;
        //     fHebName = fhebname;
        // }
        public override bool Equals(object obj)
        {
            FieldParameters e = obj as FieldParameters;
            return e.fName == fName;
        }
    }
}
