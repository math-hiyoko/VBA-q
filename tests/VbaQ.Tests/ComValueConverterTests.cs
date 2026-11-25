using System;
using kx;
using Xunit;

namespace VbaQ.Tests
{
    public sealed class ComValueConverterTests
    {
        [Fact]
        public void ConvertsKdbLongToVbaDecimal()
        {
            var result = ComValueConverter.ToComValue(9223372036854775807L);

            Assert.IsType<decimal>(result);
            Assert.Equal(9223372036854775807m, result);
        }

        [Fact]
        public void ConvertsKdbNullToVbaNull()
        {
            var result = ComValueConverter.ToComValue(c.NULL('j'));

            Assert.Null(result);
        }

        [Fact]
        public void ConvertsTemporalValuesToVbaFriendlyValues()
        {
            Assert.Equal(
                0.25d,
                (double)ComValueConverter.ToComValue(new c.Minute(360)),
                12);
            Assert.Equal(
                0.5d,
                (double)ComValueConverter.ToComValue(new TimeSpan(12, 0, 0)),
                12);
        }

        [Fact]
        public void ConvertsVectorToOneBasedVariantArray()
        {
            var result = Assert.IsAssignableFrom<Array>(
                ComValueConverter.ToComValue(new[] { 10, 20 }));

            Assert.Equal(1, result.GetLowerBound(0));
            Assert.Equal(2, result.GetUpperBound(0));
            Assert.Equal(10, result.GetValue(1));
            Assert.Equal(20, result.GetValue(2));
        }

        [Fact]
        public void ConvertsQCharListToVbaString()
        {
            var result = ComValueConverter.ToComValue("hello".ToCharArray());

            Assert.Equal("hello", result);
        }

        [Fact]
        public void ConvertsTableToHeaderAndOneBasedRows()
        {
            var table = new c.Flip(
                new c.Dict(
                    new[] { "sym", "price" },
                    new object[]
                    {
                        new[] { "MSFT", "AAPL" },
                        new[] { 400.5d, 210.25d }
                    }));

            var result = Assert.IsAssignableFrom<Array>(
                ComValueConverter.ToComValue(table));

            Assert.Equal(1, result.GetLowerBound(0));
            Assert.Equal(1, result.GetLowerBound(1));
            Assert.Equal("sym", result.GetValue(1, 1));
            Assert.Equal("price", result.GetValue(1, 2));
            Assert.Equal("MSFT", result.GetValue(2, 1));
            Assert.Equal(210.25d, result.GetValue(3, 2));
        }

        [Fact]
        public void ConvertsDictionaryToKeyValueRows()
        {
            var dictionary = new c.Dict(
                new[] { "first", "second" },
                new[] { 1, 2 });

            var result = Assert.IsAssignableFrom<Array>(
                ComValueConverter.ToComValue(dictionary));

            Assert.Equal("Key", result.GetValue(1, 1));
            Assert.Equal("Value", result.GetValue(1, 2));
            Assert.Equal("second", result.GetValue(3, 1));
            Assert.Equal(2, result.GetValue(3, 2));
        }
    }
}
