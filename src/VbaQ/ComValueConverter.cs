using System;
using kx;

namespace VbaQ
{
    internal static class ComValueConverter
    {
        public static object ToComValue(object value)
        {
            if (value == null || value == DBNull.Value)
            {
                return null;
            }

            if (c.qn(value))
            {
                return null;
            }

            if (value is c.Flip table)
            {
                return TableToArray(table);
            }

            if (value is c.Dict dictionary)
            {
                return DictionaryToArray(dictionary);
            }

            if (value is c.Date date)
            {
                return date.DateTime();
            }

            if (value is c.Month month)
            {
                return month.ToString();
            }

            if (value is c.Minute minute)
            {
                return TimeOfDayToOleDouble(minute.i, 24 * 60);
            }

            if (value is c.Second second)
            {
                return TimeOfDayToOleDouble(second.i, 24 * 60 * 60);
            }

            if (value is c.KTimespan timespan)
            {
                return timespan.t.TotalDays;
            }

            if (value is TimeSpan timeSpan)
            {
                return timeSpan.TotalDays;
            }

            if (value is Guid guid)
            {
                return guid.ToString();
            }

            if (value is char[] characters)
            {
                return new string(characters);
            }

            if (value is char character)
            {
                return character.ToString();
            }

            if (value is long signedLong)
            {
                return (decimal)signedLong;
            }

            if (value is ulong unsignedLong)
            {
                return (decimal)unsignedLong;
            }

            var array = value as Array;
            if (array != null)
            {
                return ArrayToComArray(array);
            }

            return value;
        }

        private static Array ArrayToComArray(Array source)
        {
            if (source.Rank != 1)
            {
                throw new NotSupportedException(
                    "qの戻り値として受け取れない" + source.Rank + "次元配列です。");
            }

            var result = CreateOneBasedArray(source.Length);
            for (var index = 0; index < source.Length; index++)
            {
                result.SetValue(ToComValue(source.GetValue(source.GetLowerBound(0) + index)), index + 1);
            }

            return result;
        }

        private static Array TableToArray(c.Flip table)
        {
            var columnCount = table.x == null ? 0 : table.x.Length;
            var columns = table.y;

            if (columns == null || columns.Length != columnCount)
            {
                throw new InvalidOperationException("qテーブルの列名と列データの件数が一致しません。");
            }

            if (columnCount == 0)
            {
                var emptyTable = CreateOneBasedArray(1, 1);
                emptyTable.SetValue(string.Empty, 1, 1);
                return emptyTable;
            }

            var columnArrays = new Array[columnCount];
            var rowCount = -1;
            for (var column = 0; column < columnCount; column++)
            {
                columnArrays[column] = columns[column] as Array;
                if (columnArrays[column] == null || columnArrays[column].Rank != 1)
                {
                    throw new InvalidOperationException(
                        "qテーブルの列 '" + table.x[column] + "' は1次元配列ではありません。");
                }

                if (rowCount < 0)
                {
                    rowCount = columnArrays[column].Length;
                }
                else if (columnArrays[column].Length != rowCount)
                {
                    throw new InvalidOperationException(
                        "qテーブルの列 '" + table.x[column] + "' の行数が一致しません。");
                }
            }

            var result = CreateOneBasedArray(rowCount + 1, columnCount);
            for (var column = 0; column < columnCount; column++)
            {
                result.SetValue(table.x[column], 1, column + 1);
                for (var row = 0; row < rowCount; row++)
                {
                    result.SetValue(
                        ToComValue(columnArrays[column].GetValue(
                            columnArrays[column].GetLowerBound(0) + row)),
                        row + 2,
                        column + 1);
                }
            }

            return result;
        }

        private static Array DictionaryToArray(c.Dict dictionary)
        {
            if (dictionary.x is c.Flip && dictionary.y is c.Flip)
            {
                return TableToArray(c.td(dictionary));
            }

            var keys = ValuesAsArray(dictionary.x);
            var values = ValuesAsArray(dictionary.y);
            var rowCount = Math.Max(keys.Length, values.Length);
            var result = CreateOneBasedArray(rowCount + 1, 2);
            result.SetValue("Key", 1, 1);
            result.SetValue("Value", 1, 2);

            for (var row = 0; row < rowCount; row++)
            {
                result.SetValue(row < keys.Length ? ToComValue(keys[row]) : null, row + 2, 1);
                result.SetValue(row < values.Length ? ToComValue(values[row]) : null, row + 2, 2);
            }

            return result;
        }

        private static object[] ValuesAsArray(object value)
        {
            var array = value as Array;
            if (array == null)
            {
                return new[] { value };
            }

            if (array.Rank != 1)
            {
                throw new NotSupportedException("q辞書のキーまたは値は1次元配列である必要があります。");
            }

            var result = new object[array.Length];
            for (var index = 0; index < array.Length; index++)
            {
                result[index] = array.GetValue(array.GetLowerBound(0) + index);
            }

            return result;
        }

        private static Array CreateOneBasedArray(int length)
        {
            return Array.CreateInstance(typeof(object), new[] { length }, new[] { 1 });
        }

        private static Array CreateOneBasedArray(int rows, int columns)
        {
            return Array.CreateInstance(
                typeof(object),
                new[] { rows, columns },
                new[] { 1, 1 });
        }

        private static double TimeOfDayToOleDouble(int value, int unitsPerDay)
        {
            return (double)value / unitsPerDay;
        }
    }
}
