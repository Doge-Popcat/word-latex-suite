using System;
using System.IO;
using System.Runtime.InteropServices;

[ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IDTExtensibility2
{
    void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [MarshalAs(UnmanagedType.IDispatch)] object addInInst, ref Array custom);
    void OnDisconnection(int removeMode, ref Array custom);
    void OnAddInsUpdate(ref Array custom);
    void OnStartupComplete(ref Array custom);
    void OnBeginShutdown(ref Array custom);
}

namespace WordLatexNative
{
    [ComVisible(true)]
    [Guid("6F2E7A54-3C1B-4F9A-9E7D-2B5C8A1D4E30")]
    [ProgId("WordLatexNative.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public class Connect : IDTExtensibility2
    {
        private static void Log(string message)
        {
            try
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordLatexNative");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "hook.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + Environment.NewLine);
            }
            catch { }
        }

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            Log("minimal enter");
        }

        public void OnDisconnection(int removeMode, ref Array custom) { Log("minimal exit"); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { Log("minimal startup"); }
        public void OnBeginShutdown(ref Array custom) { }
    }
}
