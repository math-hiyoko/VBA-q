using System;
using System.IO;
using Xunit;

namespace VbaQ.Tests
{
    public sealed class ConnectionTests
    {
        [Fact]
        public void OpensExecutesAndClosesConnection()
        {
            var transport = new FakeTransport { Result = new[] { 10, 20 } };
            var connection = new Connection(
                (host, port, credentials, tls) =>
                {
                    Assert.Equal("localhost", host);
                    Assert.Equal(5001, port);
                    Assert.Null(credentials);
                    Assert.False(tls);
                    return transport;
                });

            connection.Open("localhost", 5001);
            var result = Assert.IsAssignableFrom<Array>(connection.Execute("1 2"));
            connection.Close();

            Assert.True(transport.Disposed);
            Assert.False(connection.IsConnected);
            Assert.Equal("1 2", transport.Expression);
            Assert.Equal(10, result.GetValue(1));
            Assert.Equal(20, result.GetValue(2));
        }

        [Fact]
        public void AppliesCredentialsTlsAndTimeouts()
        {
            var transport = new FakeTransport();
            var connection = new Connection(
                (host, port, credentials, tls) =>
                {
                    Assert.Equal("user:password", credentials);
                    Assert.True(tls);
                    return transport;
                });

            connection.SendTimeoutMilliseconds = 1000;
            connection.ReceiveTimeoutMilliseconds = 2000;
            connection.OpenWithCredentials("kdb.example", 5010, "user:password", true);

            Assert.Equal(1000, transport.SendTimeoutMilliseconds);
            Assert.Equal(2000, transport.ReceiveTimeoutMilliseconds);
            Assert.Equal("kdb.example", connection.Host);
            Assert.Equal(5010, connection.Port);
        }

        [Fact]
        public void ConvertsExecuteArgumentsBeforeCallingTransport()
        {
            var transport = new FakeTransport { Result = 1 };
            var connection = new Connection((_, _, _, _) => transport);
            connection.Open("localhost", 5001);

            connection.ExecuteWithArgs("add", new object[] { 2, 3m });

            var first = Assert.IsType<int>(transport.Arguments[0]);
            var second = Assert.IsType<long>(transport.Arguments[1]);
            Assert.Equal(2, first);
            Assert.Equal(3L, second);
        }

        [Fact]
        public void RejectsExecutionWhenDisconnected()
        {
            var connection = new Connection(
                (_, _, _, _) => throw new InvalidOperationException("not expected"));

            var exception = Assert.Throws<InvalidOperationException>(
                () => connection.Execute("1+1"));

            Assert.Contains("接続されていません", exception.Message);
        }

        [Fact]
        public void MarksBrokenIoConnectionAsDisconnected()
        {
            var transport = new FakeTransport
            {
                Exception = new IOException("connection lost")
            };
            var connection = new Connection((_, _, _, _) => transport);
            connection.Open("localhost", 5001);

            Assert.Throws<IOException>(() => connection.Execute("1+1"));

            Assert.False(connection.IsConnected);
            Assert.True(transport.Disposed);
        }

        [Fact]
        public void PreservesExecutionErrorWhenDisposalAlsoFails()
        {
            var originalError = new IOException("connection lost");
            var transport = new FakeTransport
            {
                Exception = originalError,
                DisposeException = new InvalidOperationException("dispose failed")
            };
            var connection = new Connection((_, _, _, _) => transport);
            connection.Open("localhost", 5001);

            Assert.Same(originalError, Assert.Throws<IOException>(() => connection.Execute("1+1")));
            Assert.False(connection.IsConnected);
            Assert.True(transport.Disposed);
        }

        [Fact]
        public void DisposesTransportWhenTimeoutInitializationFails()
        {
            var originalError = new InvalidOperationException("timeout failed");
            var transport = new FakeTransport
            {
                ReceiveTimeoutException = originalError,
                DisposeException = new InvalidOperationException("dispose failed")
            };
            var connection = new Connection((_, _, _, _) => transport);

            Assert.Same(originalError, Assert.Throws<InvalidOperationException>(
                () => connection.Open("localhost", 5001)));
            Assert.False(connection.IsConnected);
            Assert.True(transport.Disposed);
        }

        private sealed class FakeTransport : IKdbTransport
        {
            public int SendTimeoutMilliseconds { get; set; }
            private int receiveTimeoutMilliseconds;
            public int ReceiveTimeoutMilliseconds
            {
                get { return receiveTimeoutMilliseconds; }
                set
                {
                    if (ReceiveTimeoutException != null)
                    {
                        throw ReceiveTimeoutException;
                    }

                    receiveTimeoutMilliseconds = value;
                }
            }
            public string Expression { get; private set; }
            public object[] Arguments { get; private set; }
            public object Result { get; set; }
            public Exception Exception { get; set; }
            public Exception ReceiveTimeoutException { get; set; }
            public Exception DisposeException { get; set; }
            public bool Disposed { get; private set; }

            public object Execute(string expression, object[] arguments)
            {
                Expression = expression;
                Arguments = arguments;
                if (Exception != null)
                {
                    throw Exception;
                }

                return Result;
            }

            public void Dispose()
            {
                Disposed = true;
                if (DisposeException != null)
                {
                    throw DisposeException;
                }
            }
        }
    }
}
