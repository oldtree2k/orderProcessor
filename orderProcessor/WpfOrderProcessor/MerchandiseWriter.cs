using System;
using System.Collections.Generic;
using System.IO;

namespace WpfOrderProcessor
{
    class MerchandiseWriter
    {
        public bool WriteMerchandises(List<Merchandise> merchandises)
        {
            string fileName = FileNamesWorksheetNames.TxtMerchandiseFileName;
            try
            {
                using (StreamWriter streamWriter = new StreamWriter(fileName, false))
                {
                    string line;
                    merchandises.ForEach(merchandise =>
                    {
                        line = merchandise.OriginalName;
                        if (!String.IsNullOrWhiteSpace(line))
                            streamWriter.WriteLine(line);
                    });
                }
            }
            catch (Exception)
            {
                // swallow it for now.   
                return false;
            }
            return true;
        }
    }
}
