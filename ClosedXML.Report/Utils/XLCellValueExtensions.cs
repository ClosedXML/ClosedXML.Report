using System;
using ClosedXML.Excel;

namespace ClosedXML.Report.Utils;

internal static class XLCellValueConverter
{
    public static XLCellValue FromObject(object obj, IFormatProvider provider = null)
    {
        return obj switch
        {
            null => Blank.Value,
            XLCellValue cellValue => cellValue,
            Blank blank => blank,
            bool logical => logical,
            string text => text,
            XLError error => error,
            DateTime dateTime => dateTime,
            TimeSpan timeSpan => timeSpan,
            sbyte number => number,
            byte number => number,
            short number => number,
            ushort number => number,
            int number => number,
            uint number => number,
            long number => number,
            ulong number => number,
            float number => number,
            double number => number,
            decimal number => number,
            _ => FromOtherObject(obj, provider)
        };
    }

    private static XLCellValue FromOtherObject(object obj, IFormatProvider provider)
    {
        // DateOnly and TimeOnly are only available since .NET 6, while the library targets .NET Standard,
        // so they are recognized by name. Like DateTime and TimeSpan, they must be written as dates and times,
        // not as text, for the number format of the cell to apply to them.
        switch (obj.GetType().FullName)
        {
            case "System.DateOnly":
                dynamic date = obj;
                return new DateTime(date.Year, date.Month, date.Day);
            case "System.TimeOnly":
                dynamic time = obj;
                return (TimeSpan)time.ToTimeSpan();
            default:
                return Convert.ToString(obj, provider);
        }
    }
}
