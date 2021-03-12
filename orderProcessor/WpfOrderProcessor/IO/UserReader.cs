using System;
using System.Collections.Generic;
using System.IO;

namespace WpfOrderProcessor
{
    class UserReader
    {
        public List<User> ReadUsers()
        {
            string fileName = FileNamesWorksheetNames.TxtUserFileName;
            List<User> users = new List<User>();
            try
            {
                if (!File.Exists(fileName))
                    return users;

                using (StreamReader streamReader = new StreamReader(fileName))
                {
                    string line;
                    while ((line = streamReader.ReadLine()) != null)
                    {
                        string[] parts = line.Split('`');
                        if (parts.Length != 2) continue;
                        users.Add(new User { Buyer = parts[0], Receiver = parts[1] });
                    }
                }
            }
            catch (Exception)
            { 
                // swallow it for now.   
            }
            return users;
        }
    }
}
