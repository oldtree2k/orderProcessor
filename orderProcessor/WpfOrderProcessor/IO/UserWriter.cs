using System;
using System.Collections.Generic;
using System.IO;

namespace WpfOrderProcessor
{
    class UserWriter
    {
        public bool WriteUsers(List<User> users)
        {
            string fileName = FileNamesWorksheetNames.TxtUserFileName;
            try
            {
                using (StreamWriter streamWriter = new StreamWriter(fileName, false))
                {
                    string line;
                    users.ForEach(user =>
                       {
                           line = user.Buyer + '`' + user.Receiver;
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
