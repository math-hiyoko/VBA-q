using System;
using System.Reflection;

namespace VbaQ
{
    internal static class VbaArgumentConverter
    {
        public static object[] ToKdbArguments(object arguments)
        {
            var array = arguments as Array;
            if (array == null)
            {
                return new[] { ToKdbValue(arguments) };
            }

            return ArrayToKdbArguments(array);
        }

        public static object ToKdbValue(object value)
        {
            if (value == null || value == DBNull.Value || value == Missing.Value)
            {
                throw new ArgumentException(
                    "VBAのNull、Empty、Nothingはq引数に変換できません。q側で空値を表す値へ変換してください。",
                    nameof(value));
            }

            if (value is bool ||
                value is Guid ||
                value is byte ||
                value is short ||
                value is int ||
                value is long ||
                value is float ||
                value is double ||
                value is char ||
                value is string ||
                value is DateTime ||
                value is TimeSpan)
            {
                return value;
            }

            if (value is decimal decimalValue)
            {
                return ToKdbNumber(decimalValue);
            }

            if (value is sbyte signedByte)
            {
                return (short)signedByte;
            }

            if (value is ushort unsignedShort)
            {
                return (int)unsignedShort;
            }

            if (value is uint unsignedInt)
            {
                return unsignedInt <= int.MaxValue
                    ? (object)(int)unsignedInt
                    : (long)unsignedInt;
            }

            if (value is ulong unsignedLong)
            {
                return unsignedLong <= long.MaxValue
                    ? (long)unsignedLong
                    : ToKdbNumber((decimal)unsignedLong);
            }

            var array = value as Array;
            if (array != null)
            {
                return ToKdbList(array);
            }

            throw new NotSupportedException(
                "VBA値の型 '" + value.GetType().FullName + "' はq引数に変換できません。");
        }

        private static object[] ArrayToKdbArguments(Array array)
        {
            if (array.Rank != 1)
            {
                throw new ArgumentException(
                    "ExecuteWithArgsの引数配列は1次元である必要があります。",
                    nameof(array));
            }

            var values = new object[array.Length];
            for (var index = 0; index < array.Length; index++)
            {
                values[index] = ToKdbValue(
                    array.GetValue(array.GetLowerBound(0) + index));
            }

            return values;
        }

        private static object ToKdbList(Array array)
        {
            if (array.Rank > 2)
            {
                throw new NotSupportedException("3次元以上のVBA配列はq引数に変換できません。");
            }

            if (array.Rank == 1)
            {
                var values = new object[array.Length];
                for (var index = 0; index < array.Length; index++)
                {
                    values[index] = ToKdbValue(array.GetValue(array.GetLowerBound(0) + index));
                }

                return CoerceHomogeneousVector(values);
            }

            var rows = new object[array.GetLength(0)];
            for (var row = 0; row < array.GetLength(0); row++)
            {
                var columns = new object[array.GetLength(1)];
                for (var column = 0; column < array.GetLength(1); column++)
                {
                    columns[column] = ToKdbValue(
                        array.GetValue(
                            array.GetLowerBound(0) + row,
                            array.GetLowerBound(1) + column));
                }

                rows[row] = CoerceHomogeneousVector(columns);
            }

            return rows;
        }

        private static object CoerceHomogeneousVector(object[] values)
        {
            if (values.Length == 0)
            {
                return values;
            }

            var elementType = values[0].GetType();
            if (elementType.IsArray)
            {
                return values;
            }

            for (var index = 1; index < values.Length; index++)
            {
                if (values[index].GetType() != elementType)
                {
                    return values;
                }
            }

            var typed = Array.CreateInstance(elementType, values.Length);
            for (var index = 0; index < values.Length; index++)
            {
                typed.SetValue(values[index], index);
            }

            return typed;
        }

        private static object ToKdbNumber(decimal value)
        {
            var integral = decimal.Truncate(value);
            if (value == integral && value >= long.MinValue && value <= long.MaxValue)
            {
                return decimal.ToInt64(value);
            }

            return Convert.ToDouble(value);
        }
    }
}
