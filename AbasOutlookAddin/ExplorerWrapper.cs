using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Interop.Outlook;

namespace AbasOutlookAddin
{
    /// <summary>
    /// COM-Standardinterface zum Ermitteln des Fensterhandles eines
    /// Office-Fensters. Das Outlook-Explorer-Objekt besitzt keine
    /// HWND-Eigenschaft, implementiert aber IOleWindow.
    /// </summary>
    [ComImport]
    [Guid("00000114-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleWindow
    {
        void GetWindow(out IntPtr phwnd);
        void ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool fEnterMode);
    }

    /// <summary>
    /// Kapselt einen Outlook Explorer und installiert die Maus-Überwachung,
    /// um einen Drag &amp; Drop in den ABAS-Client zu starten.
    /// </summary>
    public class ExplorerWrapper : IDisposable
    {
        private readonly Microsoft.Office.Interop.Outlook.Application _app;
        private readonly Explorer _explorer;
        private readonly DragDropHandler _handler;

        // Referenz halten, damit GC den Hook (und sein Delegate) nicht abräumt.
        private MouseDragWatcher _watcher;

        public ExplorerWrapper(Microsoft.Office.Interop.Outlook.Application app,
            Explorer explorer, DragDropHandler handler)
        {
            _app = app;
            _explorer = explorer;
            _handler = handler;
        }

        public void Attach()
        {
            try
            {
                IntPtr hwnd = IntPtr.Zero;
                if (_explorer is IOleWindow oleWindow)
                    oleWindow.GetWindow(out hwnd);

                _watcher = new MouseDragWatcher(_app, _explorer, _handler);
                _watcher.Install();

                Logger.Log($"Maus-Ueberwachung installiert (Explorer-HWND {hwnd}).");
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Maus-Ueberwachung konnte nicht installiert werden", ex);
            }
        }

        public void Dispose()
        {
            _watcher?.Dispose();
            _watcher = null;
        }
    }

    /// <summary>
    /// Haelt die Taste A von Outlooks Nachrichtenliste fern, solange sie als Zieh-Taste
    /// gedrueckt sein koennte (thread-lokaler WH_KEYBOARD-Hook, wie der Maus-Hook).
    ///
    /// Warum: A wird gedrueckt, BEVOR die Maustaste gedrueckt wird. In der Liste wuerde
    /// Outlook das als Eingabe werten – Strg+A markiert alle Mails, ein einzelnes A springt
    /// je nach Ansicht zum naechsten passenden Eintrag. Der Anwender zoege dann eine andere
    /// Auswahl als die, die er markiert hat.
    ///
    /// Deshalb wird A in der Liste zurueckgehalten. Kommt waehrend des Haltens kein
    /// A-Klick, war A eine ganz normale Eingabe (z. B. Strg+A): Sie wird beim Loslassen
    /// unveraendert an Outlook nachgereicht. Ausserhalb der Liste (Lesebereich, Suchfeld,
    /// Verfassen) wird A nie angefasst.
    /// </summary>
    internal sealed class TriggerKeyFilter : IDisposable
    {
        private const int WH_KEYBOARD = 2;
        private const int HC_ACTION = 0;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_KEYUP = 0x0101;

        // Kennung fuer nachgereichte Tastendruecke (dwExtraInfo von SendInput). Daran erkennt
        // der Hook seine eigenen Eingaben (GetMessageExtraInfo) und laesst sie durch.
        private static readonly IntPtr ReplayMarker = (IntPtr)0x41424153; // "ABAS"

        [StructLayout(LayoutKind.Sequential)]
        private struct KEYBDINPUT
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        // INPUT mit Platz fuer die groesste Union-Variante (MOUSEINPUT), damit cbSize stimmt.
        [StructLayout(LayoutKind.Sequential)]
        private struct INPUT
        {
            public uint type;
            public KEYBDINPUT ki;
            public uint padding1;
            public uint padding2;
        }

        private const uint INPUT_KEYBOARD = 1;
        private const uint KEYEVENTF_KEYUP = 0x0002;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        [DllImport("user32.dll")]
        private static extern IntPtr GetMessageExtraInfo();

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern IntPtr GetFocus();

        private readonly Func<IntPtr, bool> _isMessageList;
        private readonly HookProc _proc;   // Feld -> verhindert GC des Delegates
        private IntPtr _hookId = IntPtr.Zero;

        private bool _holding;          // A ist gedrueckt und wird zurueckgehalten
        private bool _usedForDrag;      // waehrend des Haltens kam ein A-Klick
        private int _replayPending;     // noch durchzulassende, selbst nachgereichte A-Nachrichten
        private bool _ctrlAtPress;      // Strg war beim Druecken von A gehalten
        private bool _shiftAtPress;     // Shift war beim Druecken von A gehalten

        private const int VK_SHIFT = 0x10;
        private const int VK_CONTROL = 0x11;

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int nVirtKey);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        public TriggerKeyFilter(Func<IntPtr, bool> isMessageList)
        {
            _isMessageList = isMessageList;
            _proc = HookCallback;
        }

        public void Install()
        {
            _hookId = SetWindowsHookEx(WH_KEYBOARD, _proc, IntPtr.Zero, GetCurrentThreadId());
            if (_hookId == IntPtr.Zero)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(),
                    "SetWindowsHookEx (WH_KEYBOARD) fehlgeschlagen.");
        }

        /// <summary>Vom Maus-Hook: Die linke Taste wurde mit gehaltenem A gedrueckt.</summary>
        public void NotifyDragGesture()
        {
            if (_holding) _usedForDrag = true;
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            // nCode == HC_NOREMOVE (3): Outlook schaut nur nach, ohne die Nachricht abzuholen.
            // Auch dann muss A verborgen bleiben, sonst reagiert die Liste darauf.
            if (nCode >= 0 && wParam.ToInt64() == MouseDragWatcher.VK_TRIGGER)
            {
                long flags = lParam.ToInt64();
                // Selbst nachgereichte Tastendruecke durchlassen. Erkannt an der Kennung – die
                // ist beim blossen Ansehen (HC_NOREMOVE) aber nicht immer gesetzt (im Test
                // beobachtet), deshalb zusaetzlich ein Zaehler: Nach einem Nachreichen gehoeren
                // die naechsten zwei abgeholten A-Nachrichten (Druecken + Loslassen) uns.
                bool ownReplay = GetMessageExtraInfo() == ReplayMarker;
                if (ownReplay || _replayPending > 0)
                {
                    if (nCode == HC_ACTION && _replayPending > 0) _replayPending--;
                    return CallNextHookEx(_hookId, nCode, wParam, lParam);
                }

                bool isUp = (flags & (1L << 31)) != 0;

                // Zustand schon beim ERSTEN Sehen der Nachricht umschalten, egal ob Outlook
                // sie nur ansieht (HC_NOREMOVE) oder abholt (HC_ACTION): Wird sie beim Ansehen
                // verschluckt, verwirft Windows sie – ein HC_ACTION kommt dann nie (im Test so
                // beobachtet; Strg+A wurde dadurch nie nachgereicht).
                if (!isUp)
                {
                    if (_holding)
                        return (IntPtr)1;           // Auto-Wiederholung, solange A gehalten wird

                    // Alt+A ist ein Menue-Kuerzel und nie eine Zieh-Geste -> nicht anfassen.
                    bool altDown = (flags & (1L << 29)) != 0;
                    if (!altDown && _isMessageList(GetFocus()))
                    {
                        _holding = true;
                        _usedForDrag = false;
                        // Zusatztasten im Moment des Drueckens merken (GetKeyState ist mit
                        // dieser Nachricht synchron). Wird Strg beim schnellen Strg+A fast
                        // gleichzeitig mit A losgelassen, kaeme ein spaeter nachgereichtes A
                        // sonst ohne Strg an – "alles markieren" fiele aus (im Test so passiert).
                        _ctrlAtPress = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
                        _shiftAtPress = (GetKeyState(VK_SHIFT) & 0x8000) != 0;
                        return (IntPtr)1;
                    }
                }
                else if (_holding)
                {
                    _holding = false;
                    if (!_usedForDrag)
                        Replay();
                    _usedForDrag = false;
                    return (IntPtr)1;
                }
            }
            return CallNextHookEx(_hookId, nCode, wParam, lParam);
        }

        /// <summary>
        /// A war kein Zieh-Vorgang -> den zurueckgehaltenen Tastendruck als echte Tastatur-
        /// eingabe nachreichen. Strg/Shift sind beim Loslassen von A ueblicherweise noch
        /// gedrueckt, Outlook sieht also z. B. ein vollstaendiges Strg+A.
        ///
        /// Bewusst SendInput statt PostMessage: Ein nachgeschobenes WM_KEYDOWN wertet Outlook
        /// nicht als Tastenkuerzel aus – Strg+A markierte damit im Test nichts.
        /// </summary>
        private void Replay()
        {
            // Zusatztasten, die beim Druecken von A gehalten wurden, inzwischen aber schon
            // losgelassen sind, kurz mit-druecken – so kommt die urspruengliche Kombination an.
            var modifiers = new System.Collections.Generic.List<ushort>();
            if (_ctrlAtPress && (GetAsyncKeyState(VK_CONTROL) & 0x8000) == 0) modifiers.Add(VK_CONTROL);
            if (_shiftAtPress && (GetAsyncKeyState(VK_SHIFT) & 0x8000) == 0) modifiers.Add(VK_SHIFT);

            var list = new System.Collections.Generic.List<INPUT>();
            foreach (var m in modifiers) list.Add(Key(m, false));
            list.Add(Key((ushort)MouseDragWatcher.VK_TRIGGER, false));
            list.Add(Key((ushort)MouseDragWatcher.VK_TRIGGER, true));
            for (int i = modifiers.Count - 1; i >= 0; i--) list.Add(Key(modifiers[i], true));

            _replayPending = 2;
            var inputs = list.ToArray();
            uint sent = SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
            if (sent != inputs.Length)
            {
                _replayPending = 0;
                Logger.Log($"Taste A konnte nicht nachgereicht werden (SendInput={sent}, Fehler {Marshal.GetLastWin32Error()}).");
            }
        }

        private static INPUT Key(ushort vk, bool up)
        {
            var input = new INPUT { type = INPUT_KEYBOARD };
            input.ki.wVk = vk;
            input.ki.dwFlags = up ? KEYEVENTF_KEYUP : 0;
            input.ki.dwExtraInfo = ReplayMarker;
            return input;
        }

        public void Dispose()
        {
            if (_hookId != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hookId);
                _hookId = IntPtr.Zero;
            }
        }
    }

    /// <summary>
    /// Erkennt einen Maus-Drag über einen THREAD-LOKALEN WH_MOUSE-Hook auf
    /// Outlooks UI-Thread. Kein globaler System-Hook, keine DLL-Injection –
    /// der Hook gilt ausschließlich für den aktuellen (Outlook-)Thread und
    /// sieht damit auch die Maus-Events der Kind-Fenster (z. B. der E-Mail-Liste),
    /// ohne dass Fensterklassen fest verdrahtet werden müssen.
    /// </summary>
    internal class MouseDragWatcher : IDisposable
    {
        private const int WH_MOUSE = 7;
        private const int HC_ACTION = 0;
        private const int WM_MOUSEMOVE = 0x0200;

        // Ab v1.7.0: LINKE Maustaste + gedrueckt gehaltene Taste A. Ohne A bleibt die linke
        // Taste komplett bei Outlook (Verschieben, Text markieren, Outlooks Anhang-Drag).
        //
        // v1.6.0 hing an der RECHTEN Taste. Das war beim Kunden "mal geht es, mal nicht":
        // Ein Rechts-Drop ist in Windows ein eigener Vorgang. Ziele zeigen dabei oft erst
        // ein Menue ("Hierher kopieren / Abbrechen") oder werten den Drop anders aus, und
        // Outlook selbst wertet den Rechtsklick als Kontextmenue-Klick. Ein Links-Drop ist
        // der Normalfall, den jedes Ziel (auch ABAS) gleich behandelt.
        private const int WM_LBUTTONDOWN = 0x0201;
        private const int WM_LBUTTONUP = 0x0202;

        /// <summary>Taste, die beim Ziehen gehalten werden muss (A).</summary>
        internal const int VK_TRIGGER = 0x41;

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int x; public int y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct MOUSEHOOKSTRUCT
        {
            public POINT pt;
            public IntPtr hwnd;
            public uint wHitTestCode;
            public IntPtr dwExtraInfo;
        }

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetCursorPos(out POINT lpPoint);

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(POINT point);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentProcessId();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        private const uint GA_ROOT = 2;

        // POSITIVLISTE: ABAS-Drag wird AUSSCHLIESSLICH gestartet, wenn der Klick in der
        // Outlook-Nachrichtenliste (die Übersicht mit "Heute/Gestern/Letzte Woche ...")
        // beginnt. Deren Fensterklasse ist "SUPERGRID". Ein Klick im Schreib-/Lesebereich,
        // im Ordnerbaum o. ä. startet damit KEINEN Drag.
        private static readonly string[] MessageListClasses =
        {
            "OutlookGrid",     // Nachrichtenliste in neueren Outlook-Versionen (M365)
            "SUPERGRID"        // Nachrichtenliste in älteren Outlook-Versionen
        };

        private static bool IsMessageList(IntPtr hwnd)
        {
            string cls = GetWindowClass(hwnd);
            foreach (var allowed in MessageListClasses)
                if (string.Equals(cls, allowed, StringComparison.OrdinalIgnoreCase))
                    return true;
            return false;
        }

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromPoint(POINT pt,
            [MarshalAs(UnmanagedType.Interface)] out Accessibility.IAccessible acc,
            [MarshalAs(UnmanagedType.Struct)] out object child);

        /// <summary>
        /// Liest ueber die Barrierefreiheits-Schnittstelle, WAS genau unter dem Mauszeiger liegt –
        /// das getroffene Element und seine uebergeordneten Elemente.
        ///
        /// Noetig, weil Anhangbereich und Nachrichtentext im selben Fenster liegen; ueber die
        /// Fensterklasse laesst sich "Anhang" nicht von "Text" unterscheiden, ueber den
        /// Elementnamen schon. Die Kette nach oben ist noetig, weil der direkte Treffer oft nur
        /// ein Teilstueck ist: Auf dem Anhang-Chip liefert er "169 bytes", erst das
        /// uebergeordnete Element heisst "Rechnung.pdf 169 bytes 1 of 1 attachments"
        /// (real gemessen an Outlook 365).
        /// </summary>
        private static System.Collections.Generic.List<string> GetAccessibleNamesAt(POINT pt)
        {
            var names = new System.Collections.Generic.List<string>();
            try
            {
                if (AccessibleObjectFromPoint(pt, out Accessibility.IAccessible acc, out object child) != 0
                    || acc == null)
                    return names;

                try { names.Add(acc.get_accName(child)); } catch { }

                object current = acc;
                for (int level = 0; level < 4; level++)
                {
                    if (!(current is Accessibility.IAccessible element)) break;
                    try { names.Add(element.get_accName(0)); } catch { }
                    try { current = element.accParent; } catch { break; }
                }
            }
            catch { }
            return names;
        }

        /// <summary>
        /// Taucht einer der markierten Anhaenge im Namen des Elements unter dem Zeiger (oder
        /// eines seiner uebergeordneten Elemente) auf? Nur dann steht der Zeiger wirklich auf
        /// einem Anhang – und nur dann darf das Add-in den Drag an sich reissen. Im Fliesstext
        /// liefert die Kette leere Namen bzw. den Dokumentnamen und faellt hier durch.
        /// </summary>
        private static bool PointerIsOnAttachment(System.Collections.Generic.IList<string> accNames,
            System.Collections.Generic.IList<Attachment> attachments)
        {
            if (accNames == null || accNames.Count == 0 || attachments == null || attachments.Count == 0)
                return false;

            foreach (var attachment in attachments)
            {
                foreach (var candidate in new[] { SafeFileName(attachment), SafeDisplayName(attachment) })
                {
                    if (string.IsNullOrWhiteSpace(candidate)) continue;
                    foreach (var name in accNames)
                    {
                        if (string.IsNullOrWhiteSpace(name)) continue;
                        if (name.IndexOf(candidate, StringComparison.OrdinalIgnoreCase) >= 0)
                            return true;
                    }
                }
            }
            return false;
        }

        private static string SafeFileName(Attachment a)
        {
            try { return a.FileName; } catch { return null; }
        }

        private static string SafeDisplayName(Attachment a)
        {
            try { return a.DisplayName; } catch { return null; }
        }

        private static string GetWindowClass(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return string.Empty;
            var sb = new System.Text.StringBuilder(256);
            int n = GetClassName(hwnd, sb, sb.Capacity);
            return n > 0 ? sb.ToString() : string.Empty;
        }

        private readonly Microsoft.Office.Interop.Outlook.Application _app;
        private readonly Explorer _explorer;
        private readonly DragDropHandler _handler;
        private readonly HookProc _proc;   // Feld -> verhindert GC des Delegates
        private IntPtr _hookId = IntPtr.Zero;

        private bool _mouseDown;
        private POINT _downPoint;
        private IntPtr _downHwnd;      // Fenster, über dem die Maustaste gedrückt wurde
        private bool _dragInProgress; // Reentrancy-Schutz (#6)
        private bool _disposed;

        // Haelt die Taste A von der Nachrichtenliste fern (siehe TriggerKeyFilter).
        private TriggerKeyFilter _keyboard;

        // Beim Mausklick gesicherte Anhang-Auswahl (siehe WM_LBUTTONDOWN).
        private System.Collections.Generic.List<Attachment> _capturedAttachments;
        private string _capturedSource;

        public MouseDragWatcher(Microsoft.Office.Interop.Outlook.Application app,
            Explorer explorer, DragDropHandler handler)
        {
            _app = app;
            _explorer = explorer;
            _handler = handler;
            _proc = HookCallback;
        }

        public void Install()
        {
            // Thread-lokaler Hook: hMod = 0, dwThreadId = aktueller (Outlook-)Thread.
            _hookId = SetWindowsHookEx(WH_MOUSE, _proc, IntPtr.Zero, GetCurrentThreadId());
            if (_hookId == IntPtr.Zero)
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error(),
                    "SetWindowsHookEx (WH_MOUSE) fehlgeschlagen.");

            try
            {
                _keyboard = new TriggerKeyFilter(IsMessageList);
                _keyboard.Install();
            }
            catch (System.Exception ex)
            {
                // Ohne Filter funktioniert das Ziehen trotzdem; nur kann A in der Liste
                // dann Outlooks Tastatursuche ausloesen.
                Logger.LogError("Tastatur-Filter fuer die Taste A nicht installiert", ex);
                _keyboard = null;
            }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode == HC_ACTION && !_dragInProgress)
            {
                int msg = wParam.ToInt32();

                if (msg == WM_LBUTTONDOWN || msg == WM_MOUSEMOVE || msg == WM_LBUTTONUP)
                {
                    var hs = (MOUSEHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(MOUSEHOOKSTRUCT));
                    switch (msg)
                    {
                        case WM_LBUTTONDOWN:
                            // Ohne gehaltenes A gehoert der Klick ganz Outlook – nichts merken,
                            // nichts abfragen, keine Verzoegerung.
                            if (!IsTriggerKeyDown())
                            {
                                _mouseDown = false;
                                ReleaseCapturedAttachments();
                                break;
                            }

                            _keyboard?.NotifyDragGesture();
                            _mouseDown = true;
                            _downPoint = hs.pt;
                            _downHwnd = hs.hwnd;   // Fenster unter dem Cursor merken

                            // Anhang-Auswahl JETZT sichern: Der Hook laeuft noch VOR Outlooks
                            // eigener Klick-Verarbeitung, die eine Mehrfachauswahl auf den
                            // angeklickten Anhang zusammenklappt. Beim spaeteren Drag-Start
                            // waere davon nur noch ein Anhang uebrig (#Mehrfachauswahl).
                            ReleaseCapturedAttachments();
                            if (!IsMessageList(_downHwnd))
                                _capturedAttachments = CaptureAttachmentSelection(out _capturedSource);
                            break;

                        case WM_MOUSEMOVE:
                            if (_mouseDown && HasMovedEnough(hs.pt))
                            {
                                _mouseDown = false;

                                // Ohne tatsaechlich gedrueckte Maustaste gibt es keinen Drag.
                                // Der Hook sieht nur Nachrichten des Outlook-UI-Threads; geht ein
                                // WM_LBUTTONUP anderswo verloren (modaler Dialog, fremdes Fenster),
                                // blieb _mouseDown bis v1.4.2 haengen. Die naechste Mausbewegung
                                // startete dann einen "Phantom-Drag", der sofort dort fallen liess,
                                // wo der Zeiger gerade stand – mit der GESAMTEN aktuellen Auswahl.
                                if (!IsDragButtonPhysicallyDown())
                                {
                                    Logger.Log("Drag verworfen: Maustaste ist gar nicht gedrueckt (verlorenes WM_LBUTTONUP).");
                                    break;
                                }

                                // Element-Drag NUR aus der Nachrichtenliste (SUPERGRID).
                                // Ausserhalb der Liste kommt ab v1.4.0 der Anhang-Drag zum Zug –
                                // aber nur, wenn Outlook tatsaechlich markierte Anhaenge meldet.
                                if (IsMessageList(_downHwnd))
                                    InitiateDrag();
                                else
                                    InitiateAttachmentDrag();
                            }
                            break;

                        case WM_LBUTTONUP:
                            _mouseDown = false;
                            break;
                    }
                }
            }

            return CallNextHookEx(_hookId, nCode, wParam, lParam);
        }

        private bool HasMovedEnough(POINT current)
        {
            return Math.Abs(current.x - _downPoint.x) > SystemInformation.DragSize.Width ||
                   Math.Abs(current.y - _downPoint.y) > SystemInformation.DragSize.Height;
        }

        private const int VK_LBUTTON = 0x01;
        private const int VK_RBUTTON = 0x02;

        /// <summary>
        /// Fragt den echten Zustand der Ziehen-Taste (ab v1.7.0 wieder die LINKE) ab –
        /// unabhaengig davon, welche Nachrichten der Hook gesehen hat.
        ///
        /// GetAsyncKeyState arbeitet mit PHYSISCHEN Tasten. Bei vertauschten Maustasten
        /// (Linkshaender) liegt die logisch linke Taste physisch rechts, deshalb die Umkehrung.
        /// </summary>
        private static bool IsDragButtonPhysicallyDown()
        {
            int key = SystemInformation.MouseButtonsSwapped ? VK_RBUTTON : VK_LBUTTON;
            return (GetAsyncKeyState(key) & 0x8000) != 0;
        }

        /// <summary>Wird die Taste A gerade gehalten?</summary>
        internal static bool IsTriggerKeyDown()
        {
            return (GetAsyncKeyState(VK_TRIGGER) & 0x8000) != 0;
        }

        private bool _textDragLogged;

        private void LogTextDragOnce(System.Collections.Generic.IList<string> overNow, int selectedCount)
        {
            if (_textDragLogged) return;
            _textDragLogged = true;
            Logger.Log($"Anhang-Drag NICHT gestartet: der Zeiger steht nicht auf einem Anhang " +
                       $"(unter dem Zeiger: '{string.Join(" | ", overNow)}', markiert: {selectedCount} " +
                       $"Anhang/Anhaenge, Klasse='{GetWindowClass(_downHwnd)}'). Outlook behaelt das " +
                       $"Ziehen – z. B. zum Markieren von Text. Wird nur einmal protokolliert.");
        }

        private static POINT CursorPoint()
        {
            GetCursorPos(out POINT p);
            return p;
        }

        /// <summary>
        /// Fuehrt den OLE-Drag aus: weiterziehen solange die linke Taste haelt, fallen lassen
        /// beim Loslassen, Esc bricht ab. Die Taste A muss waehrend des Ziehens NICHT mehr
        /// gehalten werden – sie entscheidet nur beim Druecken der Maustaste.
        ///
        /// Bewusst ueber den physischen Tastenzustand statt ueber die vom Ziel gemeldeten
        /// Tasten: Der Hook sieht nicht jede Maus-Nachricht (siehe IsDragButtonPhysicallyDown).
        /// </summary>
        private DragDropEffects PerformDrag(DataObject dragData)
        {
            IntPtr gestureWindow = _downHwnd;
            try
            {
                using (var dragSource = new Control())
                {
                    dragSource.QueryContinueDrag += (sender, e) =>
                    {
                        if (e.EscapePressed)
                        {
                            e.Action = DragAction.Cancel;
                            return;
                        }
                        e.Action = IsDragButtonPhysicallyDown() ? DragAction.Continue : DragAction.Drop;
                    };
                    return dragSource.DoDragDrop(dragData, DragDropEffects.Copy);
                }
            }
            finally
            {
                CompleteGestureInOutlook(gestureWindow);
            }
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ScreenToClient(IntPtr hWnd, ref POINT lpPoint);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        /// <summary>
        /// Reicht dem Outlook-Fenster, in dem die Geste begann, das Loslassen der Maustaste nach.
        ///
        /// Outlook hat das Druecken der Taste gesehen, das Loslassen aber nie: Das verarbeitet
        /// die OLE-Drag-Schleife selbst. Die Nachrichtenliste wartet danach weiter auf das Ende
        /// ihrer Klick-Geste und wertet den NAECHSTEN Klick als dieses Ende – der Klick bewirkt
        /// nichts. Im Test bei jedem einzelnen Drag reproduzierbar (rechte Taste in v1.6.0
        /// genauso wie linke Taste), fuer den Anwender sah das aus wie "mal reagiert Outlook,
        /// mal nicht".
        ///
        /// Die Position ist bewusst die AKTUELLE (= Drop-Ort, meist im ABAS-Fenster, also
        /// ausserhalb der Liste): Ein Loslassen dort aendert die Auswahl nicht, beendet aber
        /// Outlooks Geste.
        /// </summary>
        private static void CompleteGestureInOutlook(IntPtr window)
        {
            try
            {
                if (window == IntPtr.Zero || !IsWindow(window)) return;
                POINT pt = CursorPoint();
                ScreenToClient(window, ref pt);
                var lParam = (IntPtr)(((pt.y & 0xFFFF) << 16) | (pt.x & 0xFFFF));
                PostMessage(window, WM_LBUTTONUP, IntPtr.Zero, lParam);
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Loslassen der Maustaste konnte nicht nachgereicht werden", ex);
            }
        }

        private void InitiateDrag()
        {
            if (_dragInProgress) return;
            _dragInProgress = true;

            try
            {
                Selection selection = null;
                try { selection = _explorer.Selection; } catch { /* kein Explorer-Kontext */ }
                if (selection == null || selection.Count == 0) return;

                Logger.Log($"Drag gestartet mit {selection.Count} Element(e)");

                // Strg-Zustand einmalig festhalten: steuert, ob zusaetzlich zur .msg auch die
                // Anhaenge als eigene Dateien abgelegt werden.
                bool ctrlHeld = (Control.ModifierKeys & Keys.Control) == Keys.Control;

                DataObject dragData;

                // Standard: nur die .msg ablegen (die Anhänge stecken darin ohnehin drin).
                // Wird beim Losziehen die Strg-Taste (Ctrl) gehalten, wird eine einzelne
                // E-Mail zusätzlich mit allen Anhängen als separate Dateien abgelegt.
                if (ctrlHeld && selection.Count == 1
                    && selection[1] is MailItem mail && mail.Attachments.Count > 0)
                {
                    Logger.Log($"Strg gehalten: E-Mail als .msg + {mail.Attachments.Count} Anhang/Anhaengen ablegen");
                    dragData = _handler.CreateDragDataWithAttachments(mail);
                }
                else
                {
                    dragData = _handler.CreateDragData(selection);
                }

                if (dragData == null) return;

                // OLE Drag & Drop mit Copy (ABAS empfaengt CF_HDROP).
                DragDropEffects result = PerformDrag(dragData);

                Logger.Log($"Drag beendet, Ergebnis: {result}");

                // Ab v1.6.0 wird NIE ein Quell-Element entfernt. Das Verschieben innerhalb
                // Outlooks macht wieder Outlook selbst – per linker Maustaste, an die das
                // Add-in gar nicht mehr herangeht.
                _handler.ScheduleCleanup();
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Fehler beim Initiieren des Drags", ex);
                _handler.ScheduleCleanup();
            }
            finally
            {
                _dragInProgress = false;
            }
        }

        /// <summary>
        /// Startet einen Drag fuer die im Lesebereich bzw. in einer geoeffneten E-Mail
        /// MARKIERTEN Anhaenge (ab v1.4.0). Outlooks eigener Anhang-Drag liefert
        /// FileGroupDescriptor/FileContents – der ABAS-Client nimmt aber nur CF_HDROP an,
        /// deshalb legen wir die Anhaenge selbst als Temp-Dateien ab.
        ///
        /// Gestartet wird ausschliesslich, wenn Outlook eine nicht-leere AttachmentSelection
        /// meldet UND der Klick nachweislich auf einem dieser Anhaenge lag. Die zweite
        /// Bedingung ist ab v1.5.0 neu und behebt das gemeldete Phaenomen, dass beim Markieren
        /// von Text stattdessen ein Anhang gezogen (und beim Loslassen angehaengt) wurde.
        /// </summary>
        private void InitiateAttachmentDrag()
        {
            if (_dragInProgress) return;

            // Beim Klick gesicherte Auswahl (kann mehrere Anhaenge enthalten) ...
            var captured = _capturedAttachments;
            string capturedSource = _capturedSource;
            _capturedAttachments = null;   // ab hier gehoert die Liste dieser Methode

            // ... und die Auswahl, die Outlook JETZT meldet (nach dem Zusammenklappen
            // meist nur noch der angeklickte Anhang).
            var live = CaptureAttachmentSelection(out string liveSource);

            System.Collections.Generic.List<Attachment> attachments;
            string source;

            if (captured != null && captured.Count > (live?.Count ?? 0))
            {
                attachments = captured;
                source = capturedSource + ", Auswahl beim Klick";
                Logger.Log($"Mehrfachauswahl gerettet: beim Klick {captured.Count}, jetzt {live?.Count ?? 0} Anhang/Anhaenge.");
            }
            else
            {
                attachments = live;
                source = liveSource;
            }

            // Rueckfall (v1.7.0): Anhang direkt gegriffen, ohne ihn vorher anzuklicken. Outlook
            // markiert eine Anhang-Kachel erst beim Loslassen (= Klick), beim Ziehen meldet es
            // deshalb gar keine Auswahl. Dann den Anhang ueber den Namen der Kachel unter dem
            // Zeiger in der angezeigten Mail suchen.
            System.Collections.Generic.List<Attachment> underPointer = null;
            if (attachments == null || attachments.Count == 0)
            {
                underPointer = FindAttachmentUnderPointer(out string pointerSource);
                if (underPointer != null && underPointer.Count > 0)
                {
                    attachments = underPointer;
                    source = pointerSource + ", Anhang unter dem Zeiger";
                }
            }

            try
            {
                if (attachments == null || attachments.Count == 0)
                {
                    Logger.Log($"Drag ignoriert (kein Listen-Fenster, keine Anhang-Auswahl, Klasse='{GetWindowClass(_downHwnd)}').");
                    return;
                }

                // Der Zeiger muss JETZT auf einem der markierten Anhaenge stehen. Sonst zieht
                // der Anwender gerade Text – und Outlook meldet die Anhang-Auswahl nur, weil
                // vorher irgendwo ein Anhang angeklickt wurde.
                //
                // Bewusst die AKTUELLE Zeigerposition und nicht die beim Mausklick gemerkte:
                // Der thread-lokale Hook verpasst gelegentlich ein WM_LBUTTONDOWN (real
                // beobachtet beim Klick auf den Anhang-Chip). Dann zeigt _downHwnd noch auf die
                // VORIGE Geste – und genau daraus entstand das gemeldete Verhalten "Text wird
                // nicht markiert, stattdessen haengt der Anhang an der anderen Mail". Ein echter
                // Anhang-Drag beginnt mit wenigen Pixeln Bewegung und steht dabei noch auf dem
                // Anhang.
                // (Beim Rueckfall "Anhang unter dem Zeiger" ist das schon am Klickpunkt geprueft.)
                var overNow = GetAccessibleNamesAt(CursorPoint());
                if (!ReferenceEquals(attachments, underPointer) && !PointerIsOnAttachment(overNow, attachments))
                {
                    LogTextDragOnce(overNow, attachments.Count);
                    return;
                }

                _dragInProgress = true;
                Logger.Log($"Anhang-Drag gestartet mit {attachments.Count} Anhang/Anhaengen " +
                           $"(Quelle: {source}, Klasse='{GetWindowClass(_downHwnd)}').");

                DataObject dragData = _handler.CreateDragDataFromAttachments(attachments);

                // Rueckfall: Falls die beim Klick gesicherten COM-Referenzen inzwischen
                // veraltet sind, wenigstens den angeklickten Anhang liefern.
                if (dragData == null && !ReferenceEquals(attachments, live) && live != null && live.Count > 0)
                {
                    Logger.Log("Gesicherte Auswahl nicht mehr verwendbar – nutze aktuelle Auswahl.");
                    dragData = _handler.CreateDragDataFromAttachments(live);
                    attachments = live;
                }

                if (dragData == null)
                {
                    Logger.Log("Anhang-Drag abgebrochen: kein Anhang konnte als Datei abgelegt werden.");
                    return;
                }

                DragDropEffects result = PerformDrag(dragData);

                Logger.Log($"Anhang-Drag beendet, Ergebnis: {result}");

                // Anhaenge werden nie aus der Quell-Mail entfernt, egal wohin sie gezogen werden.
                _handler.ScheduleCleanup();
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Fehler beim Initiieren des Anhang-Drags", ex);
                _handler.ScheduleCleanup();
            }
            finally
            {
                // Beide Listen freigeben (die genutzte und die verworfene); der Rueckfall
                // oben braucht 'live' bis hierher, deshalb erst jetzt.
                ReleaseAttachments(captured);
                if (!ReferenceEquals(live, captured))
                    ReleaseAttachments(live);
                ReleaseAttachments(underPointer);
                _dragInProgress = false;
            }
        }

        /// <summary>
        /// Sucht den Anhang, dessen Kachel am Klickpunkt liegt, in der gerade angezeigten Mail
        /// (Lesebereich bzw. geoeffnete Mail – je nachdem, wo der Klick begann).
        ///
        /// Erkannt wird die Kachel am Namen, den die Barrierefreiheits-Schnittstelle meldet
        /// (z. B. "Rechnung.pdf 173 bytes 1 of 3 attachments"). Passen mehrere Dateinamen
        /// (z. B. "a.pdf" und "aa.pdf"), gewinnt der laengste – das ist der vollstaendige Name.
        /// Findet sich nichts Eindeutiges, bleibt es beim bisherigen Verhalten (kein Drag).
        /// </summary>
        private System.Collections.Generic.List<Attachment> FindAttachmentUnderPointer(out string source)
        {
            source = null;
            var names = GetAccessibleNamesAt(_downPoint);
            if (names.Count == 0) return null;

            object item = null;
            Attachments all = null;
            var result = new System.Collections.Generic.List<Attachment>();
            try
            {
                IntPtr downRoot = GetAncestor(_downHwnd, GA_ROOT);
                if (downRoot != IntPtr.Zero && downRoot == GetExplorerRootWindow())
                {
                    Selection selection = _explorer?.Selection;
                    if (selection != null && selection.Count == 1) item = selection[1];
                    ReleaseIfCom(selection);
                    source = "Lesebereich";
                }
                else if (IsAncestorOfActiveInspector(downRoot))
                {
                    item = _app?.ActiveInspector()?.CurrentItem;
                    source = "geoeffnete E-Mail";
                }

                if (item is MailItem mail) all = mail.Attachments;
                if (all == null) return null;

                Attachment best = null;
                int bestLength = 0;
                for (int i = 1; i <= all.Count; i++)
                {
                    Attachment candidate = all[i];
                    string fileName = SafeFileName(candidate);
                    bool matches = !string.IsNullOrWhiteSpace(fileName) && names.Exists(n =>
                        !string.IsNullOrWhiteSpace(n) && n.IndexOf(fileName, StringComparison.OrdinalIgnoreCase) >= 0);

                    if (matches && fileName.Length > bestLength)
                    {
                        ReleaseIfCom(best);
                        best = candidate;
                        bestLength = fileName.Length;
                    }
                    else
                    {
                        ReleaseIfCom(candidate);
                    }
                }

                if (best != null) result.Add(best);
                return result;
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Anhang unter dem Zeiger konnte nicht ermittelt werden", ex);
                ReleaseAttachments(result);
                return null;
            }
            finally
            {
                ReleaseIfCom(all);
                ReleaseIfCom(item);
            }
        }

        /// <summary>
        /// Liest die aktuell markierten Anhaenge aus und materialisiert sie als Liste.
        /// Materialisiert wird bewusst sofort: Die COM-Auswahl selbst kann sich aendern,
        /// die einzelnen Attachment-Objekte bleiben nutzbar.
        /// </summary>
        private System.Collections.Generic.List<Attachment> CaptureAttachmentSelection(out string source)
        {
            AttachmentSelection selection = GetAttachmentSelection(out source);
            var list = new System.Collections.Generic.List<Attachment>();
            if (selection == null)
                return list;

            try
            {
                foreach (object entry in selection)
                {
                    if (entry is Attachment attachment)
                        list.Add(attachment);
                    else
                        ReleaseIfCom(entry);
                }
            }
            catch (System.Exception ex)
            {
                Logger.LogError("Anhang-Auswahl konnte nicht gelesen werden", ex);
            }
            finally
            {
                ReleaseIfCom(selection);
            }

            return list;
        }

        private void ReleaseCapturedAttachments()
        {
            ReleaseAttachments(_capturedAttachments);
            _capturedAttachments = null;
            _capturedSource = null;
        }

        private static void ReleaseAttachments(System.Collections.Generic.IList<Attachment> attachments)
        {
            if (attachments == null) return;
            foreach (var attachment in attachments)
                ReleaseIfCom(attachment);
            attachments.Clear();
        }

        /// <summary>
        /// Holt die markierten Anhaenge AUSSCHLIESSLICH aus dem Fenster, in dem der Klick
        /// begann: gleiches Wurzelfenster wie der Explorer -> Lesebereich, sonst die geoeffnete
        /// E-Mail (Inspector).
        ///
        /// Bis v1.4.2 gab es hier einen Rueckfall auf die jeweils ANDERE Quelle. Genau daraus
        /// entstand das gemeldete Phaenomen: Ein Klick im Verfassen-Fenster von Mail 2 fand dort
        /// keine Anhang-Auswahl, griff dann auf den Lesebereich (Mail 1) zurueck – und haengte
        /// beim Ziehen den Anhang von Mail 1 an Mail 2. Ein Anhang aus einem anderen Fenster
        /// ist nie das, was der Anwender gerade zieht.
        /// </summary>
        private AttachmentSelection GetAttachmentSelection(out string source)
        {
            IntPtr downRoot = GetAncestor(_downHwnd, GA_ROOT);
            IntPtr explorerRoot = GetExplorerRootWindow();
            bool startedInExplorer = downRoot != IntPtr.Zero && downRoot == explorerRoot;

            if (startedInExplorer)
            {
                var fromExplorer = TryGetExplorerAttachments();
                if (fromExplorer != null && fromExplorer.Count > 0) { source = "Lesebereich"; return fromExplorer; }
                ReleaseIfCom(fromExplorer);
            }
            else if (IsAncestorOfActiveInspector(downRoot))
            {
                var fromInspector = TryGetInspectorAttachments();
                if (fromInspector != null && fromInspector.Count > 0) { source = "geoeffnete E-Mail"; return fromInspector; }
                ReleaseIfCom(fromInspector);
            }

            source = null;
            return null;
        }

        /// <summary>
        /// Stellt sicher, dass der Klick im AKTIVEN Inspector-Fenster stattfand. Sonst wuerde
        /// die Anhang-Auswahl eines anderen geoeffneten Fensters gezogen.
        /// </summary>
        private bool IsAncestorOfActiveInspector(IntPtr downRoot)
        {
            if (downRoot == IntPtr.Zero) return false;
            try
            {
                Inspector inspector = _app?.ActiveInspector();
                if (inspector is IOleWindow oleWindow)
                {
                    oleWindow.GetWindow(out IntPtr hwnd);
                    return GetAncestor(hwnd, GA_ROOT) == downRoot;
                }
            }
            catch { }
            return false;
        }

        // Die Auswahl wird bei JEDEM Klick ausserhalb der Liste abgefragt – Fehler
        // deshalb nur einmal protokollieren, sonst laeuft das Log voll.
        private bool _explorerSelectionErrorLogged;
        private bool _inspectorSelectionErrorLogged;

        private AttachmentSelection TryGetExplorerAttachments()
        {
            try
            {
                return _explorer?.AttachmentSelection;
            }
            catch (System.Exception ex)
            {
                // Wirft z. B., wenn der Lesebereich aus ist oder die Outlook-Version
                // die Eigenschaft im aktuellen Kontext nicht bedient.
                if (!_explorerSelectionErrorLogged)
                {
                    _explorerSelectionErrorLogged = true;
                    Logger.LogError("Explorer.AttachmentSelection nicht verfuegbar (wird nur einmal protokolliert)", ex);
                }
                return null;
            }
        }

        private AttachmentSelection TryGetInspectorAttachments()
        {
            try
            {
                // Inspector bewusst NICHT freigeben – Outlook haelt das aktive
                // Inspector-Fenster ohnehin, und die Selection haengt daran.
                Inspector inspector = _app?.ActiveInspector();
                return inspector?.AttachmentSelection;
            }
            catch (System.Exception ex)
            {
                if (!_inspectorSelectionErrorLogged)
                {
                    _inspectorSelectionErrorLogged = true;
                    Logger.LogError("Inspector.AttachmentSelection nicht verfuegbar (wird nur einmal protokolliert)", ex);
                }
                return null;
            }
        }

        private static void ReleaseIfCom(object obj)
        {
            try
            {
                if (obj != null && Marshal.IsComObject(obj))
                    Marshal.ReleaseComObject(obj);
            }
            catch { }
        }

        /// <summary>Wurzelfenster (Top-Level) des Outlook-Explorers, ueber IOleWindow ermittelt.</summary>
        private IntPtr GetExplorerRootWindow()
        {
            try
            {
                if (_explorer is IOleWindow oleWindow)
                {
                    oleWindow.GetWindow(out IntPtr hwnd);
                    return GetAncestor(hwnd, GA_ROOT);
                }
            }
            catch { }
            return IntPtr.Zero;
        }


        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _keyboard?.Dispose();
            _keyboard = null;
            ReleaseCapturedAttachments();
            if (_hookId != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hookId);
                _hookId = IntPtr.Zero;
            }
        }
    }
}
