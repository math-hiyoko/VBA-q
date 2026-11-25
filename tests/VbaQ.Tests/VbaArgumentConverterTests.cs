using System;
using Xunit;

namespace VbaQ.Tests
{
    public sealed class VbaArgumentConverterTests
    {
        [Fact]
        public void ConvertsOneBasedHomogeneousArrayToTypedKdbVector()
        {
            var source = Array.CreateInstance(typeof(object), new[] { 3 }, new[] { 1 });
            source.SetValue(10, 1);
            source.SetValue(20, 2);
            source.SetValue(30, 3);

            var result = VbaArgumentConverter.ToKdbValue(source);

            var integers = Assert.IsType<int[]>(result);
            Assert.Equal(new[] { 10, 20, 30 }, integers);
        }

        [Fact]
        public void ConvertsTwoDimensionalRangeArrayToRows()
        {
            var source = new object[,]
            {
                { "MSFT", 10 },
                { "AAPL", 20 }
            };

            var result = Assert.IsType<object[]>(VbaArgumentConverter.ToKdbValue(source));

            var firstRow = Assert.IsType<object[]>(result[0]);
            Assert.Equal("MSFT", firstRow[0]);
            Assert.Equal(10, firstRow[1]);
            var secondRow = Assert.IsType<object[]>(result[1]);
            Assert.Equal("AAPL", secondRow[0]);
            Assert.Equal(20, secondRow[1]);
        }

        [Fact]
        public void ConvertsIntegralDecimalToKdbLong()
        {
            var result = VbaArgumentConverter.ToKdbValue(1234567890123m);

            Assert.Equal(1234567890123L, result);
        }

        [Fact]
        public void ConvertsFractionalDecimalToKdbFloat()
        {
            var result = VbaArgumentConverter.ToKdbValue(12.5m);

            Assert.Equal(12.5d, result);
        }

        [Fact]
        public void RejectsVbaNull()
        {
            var exception = Assert.Throws<ArgumentException>(
                () => VbaArgumentConverter.ToKdbValue(DBNull.Value));

            Assert.Contains("Null", exception.Message);
        }

        [Fact]
        public void RejectsMultidimensionalExecuteArguments()
        {
            var exception = Assert.Throws<ArgumentException>(
                () => VbaArgumentConverter.ToKdbArguments(new object[1, 2]));

            Assert.Contains("1次元", exception.Message);
        }
    }
}
