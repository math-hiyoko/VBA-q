using System;
using System.IO;
using System.Runtime.InteropServices;

namespace VbaQ
{
    [ComVisible(true)]
    [Guid("4CADA74B-5929-40B6-9451-376689BCBB1E")]
    [ProgId("VbaQ.Connection")]
    [ComDefaultInterface(typeof(IConnection))]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class Connection : IConnection
    {
        private readonly object syncRoot = new object();
        private readonly KdbTransportFactory transportFactory;
        private IKdbTransport transport;
        private string host = string.Empty;
        private int port;
        private int sendTimeoutMilliseconds;
        private int receiveTimeoutMilliseconds;

        public Connection()
            : this((server, serverPort, userPassword, useTls) =>
                new KdbTransport(server, serverPort, userPassword, useTls))
        {
        }

        internal Connection(KdbTransportFactory factory)
        {
            transportFactory = factory ?? throw new ArgumentNullException(nameof(factory));
        }

        public string Host
        {
            get
            {
                lock (syncRoot)
                {
                    return host;
                }
            }
        }

        public int Port
        {
            get
            {
                lock (syncRoot)
                {
                    return port;
                }
            }
        }

        public bool IsConnected
        {
            get
            {
                lock (syncRoot)
                {
                    return transport != null;
                }
            }
        }

        public string Version
        {
            get
            {
                return typeof(Connection).Assembly.GetName().Version.ToString();
            }
        }

        public int SendTimeoutMilliseconds
        {
            get
            {
                lock (syncRoot)
                {
                    return sendTimeoutMilliseconds;
                }
            }
            set
            {
                ValidateTimeout(value, nameof(value));
                lock (syncRoot)
                {
                    if (transport != null)
                    {
                        transport.SendTimeoutMilliseconds = value;
                    }

                    sendTimeoutMilliseconds = value;
                }
            }
        }

        public int ReceiveTimeoutMilliseconds
        {
            get
            {
                lock (syncRoot)
                {
                    return receiveTimeoutMilliseconds;
                }
            }
            set
            {
                ValidateTimeout(value, nameof(value));
                lock (syncRoot)
                {
                    if (transport != null)
                    {
                        transport.ReceiveTimeoutMilliseconds = value;
                    }

                    receiveTimeoutMilliseconds = value;
                }
            }
        }

        public void Open(string host, int port)
        {
            OpenCore(host, port, null, false);
        }

        public void OpenWithCredentials(string host, int port, string userPassword, bool useTls)
        {
            if (userPassword == null)
            {
                throw new ArgumentNullException(nameof(userPassword));
            }

            OpenCore(host, port, userPassword, useTls);
        }

        public void Close()
        {
            lock (syncRoot)
            {
                var current = transport;
                transport = null;
                if (current != null)
                {
                    current.Dispose();
                }
            }
        }

        public object Execute(string expression)
        {
            return ExecuteCore(expression, null);
        }

        public object Execute1(string expression, object argument1)
        {
            return ExecuteCore(expression, new[] { VbaArgumentConverter.ToKdbValue(argument1) });
        }

        public object Execute2(string expression, object argument1, object argument2)
        {
            return ExecuteCore(
                expression,
                new[]
                {
                    VbaArgumentConverter.ToKdbValue(argument1),
                    VbaArgumentConverter.ToKdbValue(argument2)
                });
        }

        public object Execute3(
            string expression,
            object argument1,
            object argument2,
            object argument3)
        {
            return ExecuteCore(
                expression,
                new[]
                {
                    VbaArgumentConverter.ToKdbValue(argument1),
                    VbaArgumentConverter.ToKdbValue(argument2),
                    VbaArgumentConverter.ToKdbValue(argument3)
                });
        }

        public object ExecuteWithArgs(string expression, object arguments)
        {
            return ExecuteCore(expression, VbaArgumentConverter.ToKdbArguments(arguments));
        }

        private void OpenCore(string newHost, int newPort, string userPassword, bool useTls)
        {
            if (string.IsNullOrWhiteSpace(newHost))
            {
                throw new ArgumentException("kdb+ホスト名を指定してください。", nameof(newHost));
            }

            if (newPort < 1 || newPort > 65535)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(newPort),
                    "kdb+ポート番号は1から65535の範囲で指定してください。");
            }

            lock (syncRoot)
            {
                if (transport != null)
                {
                    throw new InvalidOperationException(
                        "既にkdb+へ接続しています。再接続する前にCloseを呼び出してください。");
                }

                var newTransport = transportFactory(newHost, newPort, userPassword, useTls);
                try
                {
                    newTransport.SendTimeoutMilliseconds = sendTimeoutMilliseconds;
                    newTransport.ReceiveTimeoutMilliseconds = receiveTimeoutMilliseconds;
                }
                catch
                {
                    DisposeAfterFailure(newTransport);
                    throw;
                }

                transport = newTransport;
                host = newHost;
                port = newPort;
            }
        }

        private object ExecuteCore(string expression, object[] arguments)
        {
            if (string.IsNullOrWhiteSpace(expression))
            {
                throw new ArgumentException("実行するq式を指定してください。", nameof(expression));
            }

            lock (syncRoot)
            {
                if (transport == null)
                {
                    throw new InvalidOperationException(
                        "kdb+へ接続されていません。OpenまたはOpenWithCredentialsを先に呼び出してください。");
                }

                try
                {
                    return ComValueConverter.ToComValue(transport.Execute(expression, arguments));
                }
                catch (IOException)
                {
                    var failedTransport = transport;
                    transport = null;
                    DisposeAfterFailure(failedTransport);
                    throw;
                }
                catch (ObjectDisposedException)
                {
                    var failedTransport = transport;
                    transport = null;
                    DisposeAfterFailure(failedTransport);
                    throw;
                }
            }
        }

        private static void DisposeAfterFailure(IKdbTransport failedTransport)
        {
            try
            {
                failedTransport.Dispose();
            }
            catch
            {
                // Preserve the original connection or initialization error.
            }
        }

        private static void ValidateTimeout(int value, string parameterName)
        {
            if (value < 0)
            {
                throw new ArgumentOutOfRangeException(
                    parameterName,
                    "タイムアウトは0以上のミリ秒で指定してください。");
            }
        }
    }
}
