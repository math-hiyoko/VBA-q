using System;
using System.Runtime.InteropServices;

namespace VbaQ
{
    [ComVisible(true)]
    [Guid("2E6E9AAA-835A-4AF4-BE07-A32AC31AB26E")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IConnection
    {
        [DispId(1)]
        string Host { get; }

        [DispId(2)]
        int Port { get; }

        [DispId(3)]
        bool IsConnected { get; }

        [DispId(4)]
        string Version { get; }

        [DispId(5)]
        int SendTimeoutMilliseconds { get; set; }

        [DispId(6)]
        int ReceiveTimeoutMilliseconds { get; set; }

        [DispId(10)]
        void Open(string host, int port);

        [DispId(11)]
        void OpenWithCredentials(string host, int port, string userPassword, bool useTls);

        [DispId(12)]
        void Close();

        [DispId(20)]
        object Execute(string expression);

        [DispId(21)]
        object Execute1(string expression, object argument1);

        [DispId(22)]
        object Execute2(string expression, object argument1, object argument2);

        [DispId(23)]
        object Execute3(string expression, object argument1, object argument2, object argument3);

        [DispId(24)]
        object ExecuteWithArgs(string expression, object arguments);
    }
}
