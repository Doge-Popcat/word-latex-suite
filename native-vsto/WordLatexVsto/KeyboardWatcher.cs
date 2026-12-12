using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace WordLatexVsto
{
    /// <summary>
    /// Low-level keyboard watcher: the pane must only open when the user
    /// physically types mk/dm as standalone keys, never when the text merely
    /// contains those letters (paste, existing words, IME output).
    /// </summary>
    internal static class KeyboardWatcher
    {
        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc callback, IntPtr module, uint threadId);

        [DllImport("user32.dll")]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetModuleHandle(string name);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint processId);

        private static IntPtr hook = IntPtr.Zero;
        private static HookProc callback;
        private static char previous2;
        private static char previous1;
        private static DateTime mkAt = DateTime.MinValue;
        private static DateTime dmAt = DateTime.MinValue;

        public static void Start()
        {
            if (hook != IntPtr.Zero) return;
            callback = OnKey;
            try
            {
                hook = SetWindowsHookEx(WH_KEYBOARD_LL, callback, GetModuleHandle(null), 0);
            }
            catch
            {
                hook = IntPtr.Zero;
            }
        }

        public static void Stop()
        {
            if (hook == IntPtr.Zero) return;
            try { UnhookWindowsHookEx(hook); } catch { }
            hook = IntPtr.Zero;
        }

        public static bool IsInstalled { get { return hook != IntPtr.Zero; } }
        public static bool ConsumeMk()
        {
            if ((DateTime.UtcNow - mkAt).TotalMilliseconds > 2000) return false;
            mkAt = DateTime.MinValue;
            return true;
        }

        public static bool ConsumeDm()
        {
            if ((DateTime.UtcNow - dmAt).TotalMilliseconds > 2000) return false;
            dmAt = DateTime.MinValue;
            return true;
        }

        private static bool IsWordForeground()
        {
            try
            {
                uint pid;
                GetWindowThreadProcessId(GetForegroundWindow(), out pid);
                return Process.GetProcessById((int)pid).ProcessName.Equals("WINWORD", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static IntPtr OnKey(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code >= 0 && wParam == (IntPtr)WM_KEYDOWN && IsWordForeground())
                {
                    int vk = Marshal.ReadInt32(lParam);
                    char ch = MapLetter(vk);
                    if (ch != '\0')
                    {
                        if (previous1 == 'M' && ch == 'K' && !char.IsLetter(previous2))
                        {
                            mkAt = DateTime.UtcNow;
                        }
                        if (previous1 == 'D' && ch == 'M' && !char.IsLetter(previous2))
                        {
                            dmAt = DateTime.UtcNow;
                        }
                        previous2 = previous1;
                        previous1 = ch;
                    }
                    else if (vk == 32 || vk == 13 || vk == 9)
                    {
                        previous2 = '\0';
                        previous1 = '\0';
                    }
                }
            }
            catch { }
            return CallNextHookEx(hook, code, wParam, lParam);
        }

        private static char MapLetter(int vk)
        {
            if (vk >= 'A' && vk <= 'Z') return (char)vk;
            return '\0';
        }
    }
}
