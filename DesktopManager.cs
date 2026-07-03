using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using IWshRuntimeLibrary;
using Newtonsoft.Json;

namespace DesktopOrganizer
{
    public class DesktopManager : IDisposable
    {
        [ComImport, Guid("000214E6-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellFolder
        {
            void ParseDisplayName(IntPtr hwnd, IntPtr pbc, string pszDisplayName, ref uint pchEaten, out IntPtr ppidl, ref uint pdwAttributes);
            void EnumObjects(IntPtr hwnd, int grfFlags, out IntPtr ppenumIDList);
            void BindToObject(IntPtr pidl, IntPtr pbc, [In] ref Guid riid, out IntPtr ppv);
            void BindToStorage(IntPtr pidl, IntPtr pbc, [In] ref Guid riid, out IntPtr ppv);
            void CompareIDs(int lParam, IntPtr pidl1, IntPtr pidl2);
            void CreateViewObject(IntPtr hwnd, [In] ref Guid riid, out IntPtr ppv);
            void GetAttributesOf(uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] IntPtr[] apidl, ref uint rgfInOut);
            void GetUIObjectOf(IntPtr hwnd, uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 1)] IntPtr[] apidl, [In] ref Guid riid, ref uint rgfInOut, out IntPtr ppv);
            void GetDisplayNameOf(IntPtr pidl, uint uFlags, out STRRET pName);
            void SetNameOf(IntPtr hwnd, IntPtr pidl, string pszName, uint uFlags, out IntPtr ppidlOut);
        }

        [ComImport, Guid("000214F2-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IEnumIDList
        {
            [PreserveSig]
            int Next(uint celt, out IntPtr rgelt, out uint pceltFetched);
            void Skip(uint celt);
            void Reset();
            void Clone(out IEnumIDList ppenum);
        }

        [ComImport, Guid("cde725b0-ccc9-4519-917e-325d72fab4ce"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFolderView
        {
            void GetCurrentViewMode(out uint pViewMode);
            void SetCurrentViewMode(uint ViewMode);
            void GetFolder([In] ref Guid riid, out IntPtr ppv);
            void Item(int iItemIndex, out IntPtr ppidl);
            void ItemCount(uint uFlags, out int pcItems);
            void Items(uint uFlags, [In] ref Guid riid, out IntPtr ppv);
            void GetSelectionMarkedItem(out int piItem);
            void GetFocusedItem(out int piItem);
            void GetItemPosition(IntPtr pidl, out Point ppt);
            void GetItemSpacing(out Point ppt);
            void SetItemPosition(IntPtr pidl, Point pt);
            void GetSelectionState(IntPtr pidl, out uint piState);
            void SelectAndPositionItems(uint cidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] IntPtr[] apidl, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] Point[] apt, uint dwFlags);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct STRRET
        {
            public uint uType;
            public IntPtr pOleStr;
            public IntPtr uOffset;
            public IntPtr cStr;
        }

        [DllImport("shell32.dll")]
        private static extern IntPtr SHGetDesktopFolder(out IShellFolder ppshf);

        [DllImport("shell32.dll")]
        private static extern void SHChangeNotify(int wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);

        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int nIndex);

        [DllImport("ole32.dll")]
        private static extern void CoTaskMemFree(IntPtr pv);

        private const int SM_CXICONSPACING = 13;
        private const int SM_CYICONSPACING = 14;
        private const int SHCNE_UPDATEDIR = 0x00001000;
        private const uint SHCNF_IDLIST = 0x0000;

        private readonly string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        private readonly string dbFile = Path.Combine(Application.StartupPath, "fileFirstTime.json");
        private FileSystemWatcher? watcher;
        private Dictionary<string, DateTime> firstTimeDict = new();
        private bool disposed = false;

        public DesktopManager()
        {
            watcher = new FileSystemWatcher();
            LoadDatabase();
        }

        private void LoadDatabase()
        {
            if (System.IO.File.Exists(dbFile))
            {
                try
                {
                    var json = System.IO.File.ReadAllText(dbFile);
                    firstTimeDict = JsonConvert.DeserializeObject<Dictionary<string, DateTime>>(json) ?? new();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"加载数据库失败：{ex.Message}");
                    firstTimeDict = new();
                }
            }
            else
            {
                firstTimeDict = new();
            }
        }

        private void SaveDatabase()
        {
            try
            {
                var json = JsonConvert.SerializeObject(firstTimeDict, Formatting.Indented);
                System.IO.File.WriteAllText(dbFile, json);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"保存数据库失败：{ex.Message}");
            }
        }

        private void RecordFile(string fullPath)
        {
            if (string.IsNullOrEmpty(fullPath)) return;
            if (firstTimeDict.ContainsKey(fullPath)) return;
            firstTimeDict[fullPath] = DateTime.Now;
            SaveDatabase();
        }

        public void StartWatching()
        {
            try
            {
                foreach (var file in Directory.GetFiles(desktopPath))
                    if (!IsAppIcon(file)) RecordFile(file);
                foreach (var dir in Directory.GetDirectories(desktopPath))
                    RecordFile(dir);

                watcher = new FileSystemWatcher(desktopPath)
                {
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName,
                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true
                };
                watcher.Created += (s, e) => RecordFile(e.FullPath);
                watcher.Renamed += (s, e) =>
                {
                    if (e.FullPath.StartsWith(desktopPath, StringComparison.OrdinalIgnoreCase))
                        RecordFile(e.FullPath);
                };
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"启动监听失败：{ex.Message}");
            }
        }

        private bool IsAppIcon(string path)
        {
            if (string.IsNullOrEmpty(path))
                return false;
            if (!path.EndsWith(".lnk", StringComparison.OrdinalIgnoreCase))
                return false;
            try
            {
                var shell = new WshShell();
                var shortcut = (IWshShortcut)shell.CreateShortcut(path);
                string target = shortcut.TargetPath;
                Marshal.ReleaseComObject(shortcut);
                Marshal.ReleaseComObject(shell);
                return !string.IsNullOrEmpty(target) &&
                       target.EndsWith(".exe", StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"IsAppIcon 异常: {ex.Message}");
                return false;
            }
        }

        private IFolderView? GetDesktopFolderView()
        {
            try
            {
                SHGetDesktopFolder(out IShellFolder desktopFolder);
                Guid iidFolderView = typeof(IFolderView).GUID;
                desktopFolder.CreateViewObject(IntPtr.Zero, ref iidFolderView, out IntPtr ptr);
                Marshal.ReleaseComObject(desktopFolder);
                
                if (ptr == IntPtr.Zero)
                    return null;
                
                object? obj = Marshal.GetObjectForIUnknown(ptr);
                return obj as IFolderView;
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"GetDesktopFolderView 异常：{ex.Message}");
                return null;
            }
        }

        public void Organize()
        {
            // ✅ 修复CS8600：使用可空类型
            IFolderView? folderView = null;
            IEnumIDList? enumList = null;
            IShellFolder? desktopFolder = null;

            try
            {
                int spacingX = GetSystemMetrics(SM_CXICONSPACING);
                int spacingY = GetSystemMetrics(SM_CYICONSPACING);
                if (spacingX <= 0) spacingX = 75;
                if (spacingY <= 0) spacingY = 75;

                folderView = GetDesktopFolderView();
                if (folderView == null)
                {
                    MessageBox.Show("获取桌面文件夹视图失败", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                folderView.ItemCount(0, out int itemCount);

                var allItems = new List<(IntPtr pidl, string path, Point pt)>();
                SHGetDesktopFolder(out desktopFolder);
                if (desktopFolder == null)
                {
                    MessageBox.Show("获取桌面文件夹失败", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                desktopFolder.EnumObjects(IntPtr.Zero, 0, out IntPtr enumPtr);
                if (enumPtr == IntPtr.Zero)
                {
                    MessageBox.Show("获取文件夹枚举器失败", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                object? enumObj = Marshal.GetObjectForIUnknown(enumPtr);
                enumList = enumObj as IEnumIDList;
                if (enumList == null)
                {
                    MessageBox.Show("文件夹枚举器转换失败", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                IntPtr pidl = IntPtr.Zero;
                uint fetched = 0;
                int hr = enumList.Next(1, out pidl, out fetched);
                
                while (hr == 0 && fetched == 1)
                {
                    try
                    {
                        desktopFolder.GetDisplayNameOf(pidl, 0x8000, out STRRET strret);
                        string fullPath = StrRetToPath(strret, pidl);
                        folderView.GetItemPosition(pidl, out Point pt);
                        allItems.Add((pidl, fullPath, pt));
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"处理项目异常：{ex.Message}");
                    }
                    
                    hr = enumList.Next(1, out pidl, out fetched);
                }

                var appIcons = allItems.Where(it => IsAppIcon(it.path)).ToList();
                var fileIcons = allItems.Where(it => !IsAppIcon(it.path)).ToList();

                var occupiedCells = new HashSet<(int col, int row)>();
                foreach (var app in appIcons)
                {
                    int col = (int)Math.Round((double)app.pt.X / spacingX);
                    int row = (int)Math.Round((double)app.pt.Y / spacingY);
                    occupiedCells.Add((col, row));
                }

                var sortedFiles = fileIcons
                    .Select(f => {
                        DateTime time = firstTimeDict.ContainsKey(f.path)
                            ? firstTimeDict[f.path]
                            : DateTime.Now;
                        return (f.pidl, f.path, time);
                    })
                    .OrderBy(f => f.time)
                    .ToList();

                var movePidls = new List<IntPtr>();
                var movePoints = new List<Point>();
                int colIdx = 0, rowIdx = 0;
                foreach (var file in sortedFiles)
                {
                    while (occupiedCells.Contains((colIdx, rowIdx)))
                    {
                        colIdx++;
                        int screenWidth = Screen.PrimaryScreen?.WorkingArea.Width ?? 1920;
                        if (colIdx * spacingX > screenWidth)
                        {
                            colIdx = 0;
                            rowIdx++;
                        }
                    }
                    Point targetPt = new Point(colIdx * spacingX, rowIdx * spacingY);
                    movePidls.Add(file.pidl);
                    movePoints.Add(targetPt);
                    occupiedCells.Add((colIdx, rowIdx));
                    colIdx++;
                }

                if (movePidls.Count > 0)
                {
                    folderView.SelectAndPositionItems(
                        (uint)movePidls.Count,
                        movePidls.ToArray(),
                        movePoints.ToArray(),
                        0
                    );
                }

                SHChangeNotify(SHCNE_UPDATEDIR, SHCNF_IDLIST, IntPtr.Zero, IntPtr.Zero);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"整理失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Debug.WriteLine($"Organize 异常详情：{ex}");
            }
            finally
            {
                if (folderView != null)
                {
                    try { Marshal.ReleaseComObject(folderView); }
                    catch { }
                }
                if (enumList != null)
                {
                    try { Marshal.ReleaseComObject(enumList); }
                    catch { }
                }
                if (desktopFolder != null)
                {
                    try { Marshal.ReleaseComObject(desktopFolder); }
                    catch { }
                }
            }
        }

        // ✅ 修复：只需改 string 为 string?
        private string StrRetToPath(STRRET strret, IntPtr pidl)
        {
            try
            {
                if (strret.uType == 0)  // STRRET_WSTR
                {
                    string? result = Marshal.PtrToStringUni(strret.pOleStr);
                    CoTaskMemFree(strret.pOleStr);
                    return result ?? "";
                }
                else if (strret.uType == 0x8000)  // STRRET_OFFSET
                {
                    return GetPathFromPidl(pidl);
                }
                else
                {
                    return GetPathFromPidl(pidl);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"StrRetToPath 异常：{ex.Message}");
                return "";
            }
        }

        private string GetPathFromPidl(IntPtr pidl)
        {
            try
            {
                var sb = new System.Text.StringBuilder(260);
                if (SHGetPathFromIDListW(pidl, sb, sb.Capacity))
                {
                    return sb.ToString();
                }
                return "";
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"GetPathFromPidl 异常：{ex.Message}");
                return "";
            }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern bool SHGetPathFromIDListW(IntPtr pidl, System.Text.StringBuilder pszPath, int cchPath);

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        protected virtual void Dispose(bool disposing)
        {
            if (!disposed)
            {
                if (disposing)
                {
                    watcher?.Dispose();
                    SaveDatabase();
                }
                disposed = true;
            }
        }

        ~DesktopManager()
        {
            Dispose(false);
        }
    }
}
