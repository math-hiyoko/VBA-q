using System;
using System.Text;
using kx;

namespace VbaQ
{
    internal interface IKdbTransport : IDisposable
    {
        int SendTimeoutMilliseconds { get; set; }
        int ReceiveTimeoutMilliseconds { get; set; }
        object Execute(string expression, object[] arguments);
    }

    internal delegate IKdbTransport KdbTransportFactory(
        string host,
        int port,
        string userPassword,
        bool useTls);

    internal sealed class KdbTransport : IKdbTransport
    {
        private readonly c connection;

        public KdbTransport(string host, int port, string userPassword, bool useTls)
        {
            connection = userPassword == null
                ? new c(host, port)
                : new c(host, port, userPassword, useTLS: useTls);
            c.e = Encoding.UTF8;
        }

        public int SendTimeoutMilliseconds
        {
            get { return connection.SendTimeout; }
            set { connection.SendTimeout = value; }
        }

        public int ReceiveTimeoutMilliseconds
        {
            get { return connection.ReceiveTimeout; }
            set { connection.ReceiveTimeout = value; }
        }

        public object Execute(string expression, object[] arguments)
        {
            if (arguments == null || arguments.Length == 0)
            {
                return connection.k(expression);
            }

            var request = new object[arguments.Length + 1];
            request[0] = expression.ToCharArray();
            Array.Copy(arguments, 0, request, 1, arguments.Length);
            return connection.k(request);
        }

        public void Dispose()
        {
            connection.Dispose();
        }
    }
}
