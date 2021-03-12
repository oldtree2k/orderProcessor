using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Controls;

namespace WpfOrderProcessor
{
    class NotWhiteSpaceValidationRule : ValidationRule
    {
        public override ValidationResult Validate(object value, CultureInfo cultureInfo)
        {
            ValidationResult result = new ValidationResult(true, null);
            string stringValue = (string)value;
            if (String.IsNullOrWhiteSpace(stringValue))
                result = new ValidationResult(false, "不能为空");
            return result;
        }
    }
}
