using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace AlenaTTN {
    internal sealed class CopyItem {
        public string Source, Relative;
        public long Size;
        public DateTime Modified;
        public bool ViaLink;
    }
    internal sealed class Result {
        public string Folder, Report;
        public int Copied, Linked, Links, Skipped, Errors;
        public long Bytes;
        public readonly List<string> Notes = new List<string>();
        public void Warn(string path, string why) {
            Errors++;
            Notes.Add(why + " | " + path);
        }
    }

    // Native Unicode Windows shell-link API. Load and inspect only; never Resolve or execute.
    [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
    internal class ShellLink {}
    [ComImport, Guid("000214F9-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IShellLinkW {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder file, int length, IntPtr findData, uint flags);
        void GetIDList(out IntPtr list);
        void SetIDList(IntPtr list);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder text, int length);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string text);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder directory, int length);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string directory);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder text, int length);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string text);
        void GetHotkey(out short hotkey);
        void SetHotkey(short hotkey);
        void GetShowCmd(out int command);
        void SetShowCmd(int command);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder file, int length, out int index);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string file, int index);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string file, uint reserved);
        void Resolve(IntPtr window, uint flags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string file);
    }
    internal static class Shortcuts {
        public static string Target(string path) {
            var obj = new ShellLink();
            try {
                var persist=(System.Runtime.InteropServices.ComTypes.IPersistFile)obj;
                persist.Load(path,0);
                var link=(IShellLinkW)obj;
                var buffer=new StringBuilder(32768);
                link.GetPath(buffer,buffer.Capacity,IntPtr.Zero,4); // SLGP_RAWPATH
                if(buffer.Length==0) link.GetPath(buffer,buffer.Capacity,IntPtr.Zero,0);
                string target=Environment.ExpandEnvironmentVariables(buffer.ToString());
                if (String.IsNullOrWhiteSpace(target)) throw new IOException("Цель ярлыка не определена.");
                if (!Path.IsPathRooted(target)) target = Path.Combine(Path.GetDirectoryName(path), target);
                return Path.GetFullPath(target);
            } finally { Marshal.FinalReleaseComObject(obj); }
        }
    }
    internal sealed class Builder {
        const int MaxFiles = 25000;
        const long MaxFileBytes = 16L * 1024 * 1024;
        readonly string source, outputBase;
        readonly Action<string> progress;
        readonly Func<bool> canceled;
        readonly Result result = new Result();
        readonly List<CopyItem> items = new List<CopyItem>();
        readonly HashSet<string> occupied = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int visited;
        string folder;
        long total, manifestBudget;
        public Builder(string source, string outputBase, Action<string> progress, Func<bool> canceled) {
            this.source = Canonical(source);
            this.outputBase = Canonical(outputBase);
            this.progress = progress;
            this.canceled = canceled;
        }
        static string Canonical(string path) {
            string full = Path.GetFullPath(path.Trim().Trim('"'));
            string root = Path.GetPathRoot(full);
            return full.Length == root.Length ? full : full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        static bool Within(string a, string b) {
            return a.Equals(b, StringComparison.OrdinalIgnoreCase) || a.StartsWith(b.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase);
        }
        static bool Excel(string path) {
            string ext = Path.GetExtension(path);
            return ext.Equals(".xls", StringComparison.OrdinalIgnoreCase) || ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase);
        }
        static bool IsLink(string path) { return String.Equals(Path.GetExtension(path), ".lnk", StringComparison.OrdinalIgnoreCase); }
        static bool Ignore(string name) { return name.StartsWith("~$") || name.StartsWith(".") || name.Equals("__MACOSX", StringComparison.OrdinalIgnoreCase); }
        static string Alias(string path) {
            string n = Path.GetFileNameWithoutExtension(path);
            foreach (string suffix in new[]{" - ярлык", " - shortcut"})
                if (n.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) n = n.Substring(0, n.Length - suffix.Length);
            return String.IsNullOrWhiteSpace(n) || Ignore(n) ? "ТТН" : n;
        }
        void Check() {
            if (canceled()) throw new OperationCanceledException();
        }
        string Unique(string relative, bool file) {
            string dir = Path.GetDirectoryName(relative) ?? "";
            string ext = file ? Path.GetExtension(relative) : "";
            string stem = file ? Path.GetFileNameWithoutExtension(relative) : Path.GetFileName(relative);
            string candidate = relative;
            for (int i=2; !occupied.Add(candidate); i++) candidate = Path.Combine(dir, stem + " (" + i + ")" + ext);
            return candidate;
        }
        void Add(string path, string relative, bool linked) {
            if (!Excel(path) || Ignore(Path.GetFileName(path))) { result.Skipped++; return; }
            FileInfo fi;
            try {
                fi = new FileInfo(path);
                if (fi.Length < 1 || fi.Length > MaxFileBytes) {
                    result.Warn(path, "Пустой Excel или размер больше 16 МБ");
                    return;
                }
            } catch (Exception ex) { result.Warn(path, ex.Message); return; }
            relative = Unique(relative, true);
            // Old Windows/Office installations can reject very long paths.
            if (Path.Combine(folder, relative).Length >= 248) { result.Warn(path,"Слишком длинный путь копии"); return; }
            if (items.Count >= MaxFiles) throw new InvalidOperationException("Больше 25 000 Excel. Выберите более узкую папку.");
            long nextBudget = manifestBudget + Encoding.UTF8.GetByteCount(relative) + 100;
            if (nextBudget > 15L*1024*1024) throw new InvalidOperationException("Список файлов слишком большой. Выберите раздел папки.");
            manifestBudget = nextBudget;
            items.Add(new CopyItem { Source=path, Relative=relative, Size=fi.Length, Modified=fi.LastWriteTimeUtc, ViaLink=linked });
            total += fi.Length;
        }
        void Walk(string directory, string relative, bool linked, HashSet<string> ancestors, int depth) {
            Check();
            if (++visited > 100000) throw new InvalidOperationException("Слишком много папок. Выберите раздел.");
            if (depth > 64 || Within(directory,outputBase) || Within(outputBase,directory)) {
                result.Warn(directory,"Слишком глубокая вложенность или путь содержит папку копий"); return;
            }
            if (!ancestors.Add(directory)) { result.Warn(directory,"Цикл ярлыков"); return; }
            try {
                string[] entries;
                try {
                    if ((File.GetAttributes(directory)&FileAttributes.ReparsePoint)!=0) {
                        result.Warn(directory,"Системная ссылка на папку (junction/symlink) пропущена"); return;
                    }
                    entries = Directory.GetFileSystemEntries(directory);
                    Array.Sort(entries,StringComparer.OrdinalIgnoreCase);
                } catch (Exception ex) { result.Warn(directory,ex.Message); return; }
                foreach (string entry in entries) {
                    Check();
                    string name = Path.GetFileName(entry);
                    if (Ignore(name)) continue;
                    if ((items.Count + result.Links)%50==0) progress("Поиск Excel: " + items.Count + " | ярлыки: " + result.Links);
                    FileAttributes attrs;
                    try { attrs = File.GetAttributes(entry); }
                    catch (Exception ex) { result.Warn(entry,ex.Message); continue; }
                    if ((attrs & FileAttributes.ReparsePoint)!=0) { result.Warn(entry,"Системная ссылка (junction/symlink) пропущена"); continue; }
                    if ((attrs & FileAttributes.Directory)!=0) {
                        Walk(Canonical(entry),Unique(Path.Combine(relative,name),false),linked,ancestors,depth+1);
                    } else if (IsLink(entry)) {
                        result.Links++;
                        string target;
                        FileAttributes targetAttrs;
                        try {
                            target = entry;
                            var chain=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            while (IsLink(target)) {
                                if (chain.Count>=16 || !chain.Add(target)) throw new IOException("Цикл или слишком длинная цепочка ярлыков.");
                                target=Shortcuts.Target(target);
                            }
                            target=Canonical(target);
                            if (Within(target,outputBase)) throw new IOException("Ярлык ведёт в папку копий.");
                            targetAttrs=File.GetAttributes(target);
                            if ((targetAttrs&FileAttributes.ReparsePoint)!=0) throw new IOException("Цель — системная ссылка.");
                        } catch(Exception ex) { result.Warn(entry,"Не удалось прочитать ярлык: "+ex.Message); continue; }
                        string alias=Alias(entry);
                        if ((targetAttrs&FileAttributes.Directory)!=0) {
                            Walk(target,Unique(Path.Combine(relative,alias),false),true,ancestors,depth+1);
                        } else if (Excel(target)) {
                            if (Excel(alias)) alias=Path.GetFileNameWithoutExtension(alias);
                            Add(target,Path.Combine(relative,alias+Path.GetExtension(target)),true);
                        } else {
                            result.Warn(entry,"Ярлык не ведёт к XLS, XLSX или папке");
                        }
                    } else if (Excel(entry)) {
                        Add(entry,Path.Combine(relative,name),linked);
                    } else if (name.EndsWith(".url",StringComparison.OrdinalIgnoreCase) || name.EndsWith(".xlsm",StringComparison.OrdinalIgnoreCase) || name.EndsWith(".xlsb",StringComparison.OrdinalIgnoreCase)) {
                        result.Warn(entry,"Неподдерживаемый тип (сайт принимает XLS и XLSX)");
                    } else result.Skipped++;
                }
            } finally { ancestors.Remove(directory); }
        }
        public Result Run() {
            if (!Directory.Exists(source)) throw new DirectoryNotFoundException("Папка недоступна. Проверьте путь и подключение к сети.");
            if (Within(outputBase,source) || Within(source,outputBase)) throw new IOException("Выберите именно папку с ТТН, а не диск, профиль Windows или старую папку копий.");
            string run=Path.Combine(outputBase,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,6));
            string rootName=Path.GetFileName(source);
            if (String.IsNullOrWhiteSpace(rootName) || Ignore(rootName)) rootName="Общие ТТН";
            folder=Path.Combine(run,rootName);
            Walk(source,"",false,new HashSet<string>(StringComparer.OrdinalIgnoreCase),0);
            Check();
            Directory.CreateDirectory(run);
            result.Report=Path.Combine(run,"Отчёт.txt");
            try {
                if (items.Count>0) {
                    // Local output. Preflight if Windows provides available disk space.
                    long free=-1;
                    try { free = new DriveInfo(Path.GetPathRoot(run)).AvailableFreeSpace; } catch (Exception) {}
                    if (free>=0 && total + 32L*1024*1024>free) throw new IOException("Недостаточно места для копий. Нужно примерно "+(total/1024/1024+32)+" МБ.");
                    Directory.CreateDirectory(folder);
                    int n=0;
                    foreach (CopyItem item in items) {
                        Check(); n++;
                        if (n==1 || n%25==0 || n==items.Count) progress("Копирование "+n+" из "+items.Count+" Excel…");
                        string dest=Path.Combine(folder,item.Relative);
                        bool created=false;
                        try {
                            FileInfo fi=new FileInfo(item.Source);
                            if (fi.Length!=item.Size || fi.LastWriteTimeUtc!=item.Modified) throw new IOException("Документ изменился при подготовке. Обновите каталог.");
                            Directory.CreateDirectory(Path.GetDirectoryName(dest));
                            // CreateNew avoids overwriting even if a path collides.
                            using (var input=new FileStream(item.Source,FileMode.Open,FileAccess.Read,FileShare.Read))
                            using (var output=new FileStream(dest,FileMode.CreateNew,FileAccess.Write,FileShare.None)) {
                                created=true;
                                input.CopyTo(output);
                            }
                            fi.Refresh();
                            if (new FileInfo(dest).Length!=item.Size || fi.Length!=item.Size || fi.LastWriteTimeUtc!=item.Modified) throw new IOException("Размер или дата исходника изменились.");
                            result.Copied++;
                            if (item.ViaLink) result.Linked++;
                            result.Bytes+=item.Size;
                        } catch (Exception ex) {
                            if (created) {
                                try { File.Delete(dest); }
                                catch (Exception cleanup) { throw new IOException("Не удалось убрать неполную копию. Не используйте эту папку.",cleanup); }
                            }
                            result.Warn(item.Source,ex.Message);
                        }
                    }
                    if (result.Copied>0) result.Folder=folder;
                }
            } catch {
                // Incomplete results are never exposed as a ready catalog.
                result.Folder=null;
                throw;
            } finally {
                var lines=new List<string> {
                    "ТТН-помощник Windows 1.0", "Источник: "+source,
                    "Готовых Excel: "+result.Copied, "Из ярлыков и папок-ярлыков: "+result.Linked,
                    "Встречено ярлыков: "+result.Links, "Проблемы: "+result.Errors, "Другие файлы пропущены: "+result.Skipped,
                    "Папка копий: "+(result.Folder ?? "не готова"), "", "Детали:"
                };
                lines.AddRange(result.Notes);
                File.WriteAllLines(result.Report,lines,new UTF8Encoding(true));
            }
            return result;
        }
    }

    internal sealed class MainWindow : Form {
        readonly TextBox path = new TextBox(), resultBox = new TextBox();
        readonly Label status=new Label();
        readonly Button choose=new Button(), build=new Button(), cancel=new Button(), open=new Button(), copy=new Button(), site=new Button(), log=new Button();
        volatile bool stop;
        Result result;
        bool busy;
        static readonly string Output=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"TTN-Helper");
        public MainWindow() {
            Text="ТТН — помощник Windows";
            StartPosition=FormStartPosition.CenterScreen;
            ClientSize=new Size(780,435); MinimumSize=new Size(796,474);
            Font=new Font("Segoe UI",10F); BackColor=Color.FromArgb(239,244,240);
            var layout=new TableLayoutPanel { Dock=DockStyle.Fill, Padding=new Padding(24), ColumnCount=1, RowCount=9 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            Controls.Add(layout);
            var heading=new Label { Text="Подготовка папки ТТН",Font=new Font("Segoe UI",21F,FontStyle.Bold),ForeColor=Color.FromArgb(34,71,53),AutoSize=true };
            layout.Controls.Add(heading);
            layout.Controls.Add(new Label { Text="Находит настоящие Excel, в том числе через ярлыки. Создаёт отдельные копии на этом компьютере; оригиналы не изменяет.", AutoSize=true, MaximumSize=new Size(715,0),Margin=new Padding(3,8,3,14) });
            layout.Controls.Add(new Label { Text="1. Исходная папка «Общие ТТН» (локальная или сетевая)",AutoSize=true });
            var row=new TableLayoutPanel { Dock=DockStyle.Fill,ColumnCount=2,AutoSize=true };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,138));
            path.Dock=DockStyle.Fill; path.Margin=new Padding(0,5,8,5); row.Controls.Add(path);
            choose.Text="Выбрать…"; choose.Dock=DockStyle.Fill; choose.Click+=(s,e)=>Choose(); row.Controls.Add(choose); layout.Controls.Add(row);
            var action=new FlowLayoutPanel { AutoSize=true,Dock=DockStyle.Fill,WrapContents=false,Margin=new Padding(0,8,0,6) };
            build.Text="2. Подготовить папку"; build.AutoSize=true; build.BackColor=Color.FromArgb(44,110,80); build.ForeColor=Color.White; build.FlatStyle=FlatStyle.Flat; build.Padding=new Padding(8,3,8,3); build.Click+=(s,e)=>Start(); action.Controls.Add(build);
            cancel.Text="Остановить";cancel.AutoSize=true;cancel.Enabled=false;cancel.Click+=(s,e)=>{stop=true;status.Text="Останавливаем после текущей операции…";};action.Controls.Add(cancel);
            layout.Controls.Add(action);
            status.Text="Выберите папку или вставьте её путь из Проводника.";status.AutoSize=true;status.MaximumSize=new Size(715,0);status.Margin=new Padding(3,5,3,7);layout.Controls.Add(status);
            resultBox.ReadOnly=true;resultBox.Dock=DockStyle.Fill;resultBox.Text="Здесь появится путь к готовой папке.";layout.Controls.Add(resultBox);
            var links=new FlowLayoutPanel { AutoSize=true,Dock=DockStyle.Fill,WrapContents=true };
            foreach (Button b in new[]{open,copy,site,log}) { b.AutoSize=true;b.Padding=new Padding(3);b.Enabled=false;links.Controls.Add(b); }
            open.Text="Открыть папку";open.Click+=(s,e)=>Launch(result.Folder);
            copy.Text="Скопировать путь";copy.Click+=(s,e)=>{try { Clipboard.SetText(result.Folder); status.Text="Путь скопирован. Вставьте его в адресную строку окна выбора папки на сайте."; } catch(Exception ex){MessageBox.Show(ex.Message);} };
            site.Text="Открыть сайт";site.Click+=(s,e)=>Launch("https://alena-ttn-assistant.streamlit.app/");
            log.Text="Отчёт";log.Click+=(s,e)=>Launch(result.Report);
            layout.Controls.Add(links);
            layout.Controls.Add(new Label { Text="3. В приложении нажмите «Выбрать папку с ТТН» и укажите готовую папку. После изменений исходников подготовьте её заново.",AutoSize=true,MaximumSize=new Size(715,0),Margin=new Padding(3,9,3,5) });
            FormClosing+=(s,e)=>{if(busy){e.Cancel=true;stop=true;status.Text="Дождитесь остановки текущей операции."; }};
        }
        void Launch(string value) {
            try { Process.Start(new ProcessStartInfo(value){UseShellExecute=true}); }
            catch(Exception ex){MessageBox.Show(ex.Message,"Не удалось открыть");}
        }
        void Choose() {
            using(var dlg=new FolderBrowserDialog {Description="Выберите общую папку с ТТН, включая сетевую",ShowNewFolderButton=false}) {
                if (Directory.Exists(path.Text)) dlg.SelectedPath=path.Text;
                if(dlg.ShowDialog(this)==DialogResult.OK) path.Text=dlg.SelectedPath;
            }
        }
        void Start() {
            if (busy) return;
            string source=path.Text.Trim().Trim('"');
            if (source.Length==0) {MessageBox.Show("Укажите папку с ТТН.");return;}
            busy=true;stop=false;result=null;
            path.Enabled=choose.Enabled=build.Enabled=false;cancel.Enabled=true;
            open.Enabled=copy.Enabled=site.Enabled=log.Enabled=false;
            resultBox.Text=""; status.Text="Ищу шаблоны и цели ярлыков…";
            var thread=new Thread(()=>{
                try {
                    Result r=new Builder(source,Output, msg=>BeginInvoke((Action)(()=>{if(!stop)status.Text=msg;})),()=>stop).Run();
                    BeginInvoke((Action)(()=>Finish(r,null)));
                } catch(Exception ex) { BeginInvoke((Action)(()=>Finish(null,ex))); }
            });
            thread.IsBackground=true;thread.SetApartmentState(ApartmentState.STA);thread.Start();
        }
        void Finish(Result r,Exception ex) {
            busy=false;path.Enabled=choose.Enabled=build.Enabled=true;cancel.Enabled=false;
            result=r;
            if(ex!=null) {
                status.Text=ex is OperationCanceledException?"Остановлено. Подготовьте папку снова.":"Не удалось подготовить папку: "+ex.Message;
                return;
            }
            log.Enabled=true;
            status.Text="Готовых Excel: "+r.Copied+" | Через ярлыки: "+r.Linked+" | Проблемы: "+r.Errors+(r.Errors>0?". Откройте отчёт, если ожидали больше файлов.":"");
            if(r.Copied==0) {resultBox.Text="Нет доступных XLS/XLSX. Проверьте отчёт и доступ к сети.";return;}
            resultBox.Text=r.Folder;open.Enabled=copy.Enabled=site.Enabled=true;
        }
    }
    static class Program {
        [STAThread] static void Main() {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainWindow());
        }
    }
}
