using System;
using System.Collections.Generic;
using System.IO;

namespace WpfOrderProcessor
{
    class MerchandiseReader
    {
        public List<Merchandise> ReadMerchandises()
        {
            string fileName = FileNamesWorksheetNames.TxtMerchandiseFileName;
            List<Merchandise> merchandises = new List<Merchandise>();
            try
            {
                if (!File.Exists(fileName))
                    return merchandises;

                using (StreamReader streamReader = new StreamReader(fileName))
                {
                    string line;
                    while ((line = streamReader.ReadLine()) != null)
                    {
                        if (String.IsNullOrWhiteSpace(line)) continue;
                        Merchandise merchandise = new Merchandise(line.Trim());
                        merchandises.Add(merchandise);
                    }
                }
            }
            catch (Exception)
            {
                // swallow it for now.   
            }
            return merchandises;
        }
    }
}
