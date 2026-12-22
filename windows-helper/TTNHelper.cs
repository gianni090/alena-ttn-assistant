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
        public int Restored, Missing, Remote, Denied, Unreadable;
        public string FirstMissing;
        public string Summary() {
            return "ТТН 1.2. Excel: "+Copied+", ярлыков: "+Links+", Excel через ярлыки: "+Linked+
                ", пути восстановлены: "+Restored+", проблем: "+Errors+
                ". Цели ярлыков: локально не найдены "+Missing+", сеть или диск недоступны "+Remote+
                ", нет прав "+Denied+", путь не прочитан "+Unreadable+".";
        }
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
    // Read only the relative path explicitly stored by the shortcut's creator.
    // No disk search, candidate ranking, Shell Resolve or shortcut writeback.
    internal static class SavedPath {
        static void Skip(BinaryReader r,long size) {
            var s=r.BaseStream;
            if(size<0 || size>s.Length-s.Position) throw new InvalidDataException();
            s.Position+=size;
        }
        static string Read(BinaryReader r) {
            if(r.BaseStream.Length<76 || r.BaseStream.Length>4*1024*1024 || r.ReadUInt32()!=76 ||
               new Guid(r.ReadBytes(16))!=typeof(ShellLink).GUID) return null;
            uint flags=r.ReadUInt32();
            if ((flags&8)==0) return null;
            Skip(r,52);
            if((flags&1)!=0) Skip(r,r.ReadUInt16());
            if((flags&2)!=0) {
                long n=r.ReadUInt32(); if(n<28) return null;
                Skip(r,n-4);
            }
            int width=(flags&128)!=0?2:1;
            if((flags&4)!=0) Skip(r,r.ReadUInt16()*width);
            int length=r.ReadUInt16()*width;
            if(length<1 || length>65534) return null;
            byte[] data=r.ReadBytes(length);
            if(data.Length!=length) return null;
            return (width==2?Encoding.Unicode:Encoding.Default).GetString(data);
        }
        public static string Local(string link,string old) {
            try {
                if(String.IsNullOrEmpty(old) || old.StartsWith(@"\\") || link.StartsWith(@"\\")) return null;
                string relative;
                using(var r=new BinaryReader(File.Open(link,FileMode.Open,FileAccess.Read,FileShare.Read))) relative=Read(r);
                if(String.IsNullOrWhiteSpace(relative) || relative.IndexOfAny(new char[]{':','\0','*','?'})>=0 ||
                   Path.IsPathRooted(relative)) return null;
                string rel=relative.Replace('/','\\');
                string tail=rel;
                int up=0;
                while(tail.StartsWith(@".\") || tail.StartsWith(@"..\")) {
                    if(tail.StartsWith(@"..\") && ++up>8) return null;
                    tail=tail.Substring(tail.IndexOf('\\')+1);
                }
                if(String.IsNullOrWhiteSpace(tail) || tail.Split('\\').Any(s=>s.Length==0 || s==".." || s==".") ||
                   !old.EndsWith("\\"+tail,StringComparison.OrdinalIgnoreCase)) return null;
                string candidate=Path.GetFullPath(Path.Combine(Path.GetDirectoryName(link),rel));
                if(candidate.Equals(old,StringComparison.OrdinalIgnoreCase)) return null;
                var attrs=File.GetAttributes(candidate);
                if((attrs&FileAttributes.ReparsePoint)!=0) return null;
                if((attrs&FileAttributes.Directory)==0 && !Builder.Excel(candidate)) return null;
                if((attrs&FileAttributes.Directory)!=0 && Builder.Excel(old)) return null;
                return candidate;
            } catch(IOException) {return null;} catch(UnauthorizedAccessException) {return null;}
              catch(ArgumentException) {return null;} catch(NotSupportedException) {return null;}
        }
    }

    internal sealed class Recovery {
        // A mapping applies only during this run of the window, after confirmation.
        public readonly Dictionary<string,string> Folders=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        public string Remap(string old) {
            if(String.IsNullOrEmpty(old) || !Builder.Excel(old)) return null;
            string parent=Path.GetDirectoryName(old), folder;
            if(String.IsNullOrEmpty(parent) || !Folders.TryGetValue(parent,out folder)) return null;
            string path=Path.Combine(folder,Path.GetFileName(old));
            return File.Exists(path)?path:null;
        }
    }
    internal static class Shortcuts {
        public static string Target(string path,Result result,Recovery recovery) {
            var obj = new ShellLink();
            try {
                var persist=(System.Runtime.InteropServices.ComTypes.IPersistFile)obj;
                try {persist.Load(path,0);} catch(UnauthorizedAccessException) {result.Denied++;throw;}
                catch(COMException) {result.Unreadable++;throw new IOException("Windows не прочитала файл ярлыка. Проверьте его свойства в Проводнике.");}
                var link=(IShellLinkW)obj;
                var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                Exception issue=null;
                string original=null;
                // Ask the Shell for its current file-system path first. A stored
                // raw path can refer to a drive which no longer exists.
                foreach(uint flags in new uint[]{0,4}) {
                    try {
                        var buffer=new StringBuilder(32768);
                        link.GetPath(buffer,buffer.Capacity,IntPtr.Zero,flags);
                        string target=Environment.ExpandEnvironmentVariables(buffer.ToString());
                        if (String.IsNullOrWhiteSpace(target)) continue;
                        if (!Path.IsPathRooted(target)) target=Path.Combine(Path.GetDirectoryName(path),target);
                        target=Path.GetFullPath(target);
                        if (!seen.Add(target)) continue;
                        if(original==null) original=target;
                        File.GetAttributes(target);
                        return target;
                    } catch(UnauthorizedAccessException) {
                        result.Denied++;
                        throw new IOException("Нет прав на чтение цели. Проверьте доступ с этого компьютера. "+original);
                    } catch(Exception ex) { issue=ex; }
                }
                if(original==null) {
                    result.Unreadable++;
                    throw new IOException("Windows не вернула путь. Проверьте поле «Объект» в свойствах ярлыка.");
                }
                string replacement=recovery.Remap(original);
                bool manual=replacement!=null;
                if(!manual && (issue is FileNotFoundException || issue is DirectoryNotFoundException || issue is DriveNotFoundException))
                    replacement=SavedPath.Local(path,original);
                if(replacement!=null) {
                    result.Restored++;
                    result.Notes.Add((manual?"По выбранной папке: ":"По относительному пути: ")+path+" | "+original+" → "+replacement);
                    return replacement;
                }
                if(Builder.Excel(original) && result.FirstMissing==null && !recovery.Folders.ContainsKey(Path.GetDirectoryName(original)))
                    result.FirstMissing=original;
                bool remote=original.StartsWith(@"\\") || issue is DriveNotFoundException;
                try {
                    var drive=new DriveInfo(Path.GetPathRoot(original));
                    remote=remote || drive.DriveType==DriveType.Network || drive.DriveType==DriveType.NoRootDirectory;
                } catch(Exception) {}
                if(remote) result.Remote++; else result.Missing++;
                string help=remote?"Сеть или диск недоступны. Проверьте подключение и доступ к общей папке.":
                    "Исходник не найден. Проверьте, где сейчас лежит файл или папка.";
                throw new IOException(help+" "+original+" "+(issue==null?"":issue.Message));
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
        public Result Diagnostics { get {return result;} }
        readonly Recovery recovery;
        int visited;
        string folder;
        long total, manifestBudget;
        public Builder(string source, string outputBase, Action<string> progress, Func<bool> canceled, Recovery recovery=null) {
            this.recovery=recovery??new Recovery();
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
        internal static bool Excel(string path) {
            string ext = Path.GetExtension(path);
            return ext.Equals(".xls", StringComparison.OrdinalIgnoreCase) || ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase);
        }
        static bool IsLink(string path) { return String.Equals(Path.GetExtension(path), ".lnk", StringComparison.OrdinalIgnoreCase); }
        static bool Ignore(string name) { return name.StartsWith("~$") || name.StartsWith(".") || name.Equals("__MACOSX", StringComparison.OrdinalIgnoreCase); }
        static string Alias(string path) {
            string n = Path.GetFileNameWithoutExtension(path).TrimEnd(' ','.');
            foreach (string suffix in new[]{" - ярлык", " - shortcut"})
                if (n.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) n = n.Substring(0, n.Length - suffix.Length);
            n=n.TrimEnd(' ','.');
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
            // Keep the workbook name and as much of the route as fits.
            if (folder.Length+1+relative.Length>=248) {
                string name=Path.GetFileName(relative);
                string shortened=Unique(Path.Combine("Длинные пути",name),true);
                if (folder.Length+1+shortened.Length>=248) { result.Warn(path,"Слишком длинный путь. Выберите более узкую папку."); return; }
                result.Notes.Add("Путь копии сокращён: "+relative+" → "+shortened);
                relative=shortened;
            }
            if (items.Count >= MaxFiles) throw new InvalidOperationException("Больше 25 000 Excel. Выберите более узкую папку.");
            long nextBudget = manifestBudget + Encoding.UTF8.GetByteCount(relative) + 100;
            if (nextBudget > 15L*1024*1024) throw new InvalidOperationException("Список файлов слишком большой. Выберите раздел папки.");
            manifestBudget = nextBudget;
            items.Add(new CopyItem { Source=path, Relative=relative, Size=fi.Length, Modified=fi.LastWriteTimeUtc, ViaLink=linked });
            total += fi.Length;
        }
        string Follow(string path) {
            var chain=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            while (IsLink(path)) {
                Check();
                if (chain.Count>=16 || !chain.Add(path)) throw new IOException("Цикл или слишком длинная цепочка ярлыков.");
                if ((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) throw new IOException("Системная ссылка не поддерживается.");
                path=Canonical(Shortcuts.Target(path,result,recovery));
                if (Within(path,outputBase)) throw new IOException("Ярлык ведёт в папку копий.");
            }
            if ((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0) throw new IOException("Цель — системная ссылка.");
            return path;
        }
        static string ViaName(string link,string target) {
            string alias=Alias(link);
            if (Excel(alias)) alias=Path.GetFileNameWithoutExtension(alias);
            return alias+Path.GetExtension(target);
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
                            target=Follow(entry);
                            targetAttrs=File.GetAttributes(target);
                        } catch(Exception ex) { result.Warn(entry,"Не удалось прочитать ярлык: "+ex.Message); continue; }
                        string alias=Alias(entry);
                        if ((targetAttrs&FileAttributes.Directory)!=0) {
                            Walk(target,Unique(Path.Combine(relative,alias),false),true,ancestors,depth+1);
                        } else if (Excel(target)) {
                            Add(target,Path.Combine(relative,ViaName(entry,target)),true);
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
            Check();
            bool linked=IsLink(source) && !Directory.Exists(source);
            if (linked) result.Links++;
            string root=linked ? Follow(source) : source;
            if (Within(outputBase,root) || Within(root,outputBase)) throw new IOException("Выберите именно папку с ТТН, а не диск, профиль Windows или старую папку копий.");
            if (!Directory.Exists(root) && !File.Exists(root)) throw new DirectoryNotFoundException("Путь недоступен. Проверьте сеть и права. Откройте папку в Проводнике и скопируйте адрес через Ctrl+L, Ctrl+C.");
            var attr=File.GetAttributes(root);
            if ((attr&FileAttributes.ReparsePoint)!=0) throw new IOException("Системная ссылка не поддерживается. Укажите обычную папку.");
            bool isFolder=(attr&FileAttributes.Directory)!=0;
            if (!isFolder && !Excel(root)) throw new IOException("Поддерживаются только папки, XLS, XLSX и ярлыки Windows к ним.");
            string run=Path.Combine(outputBase,DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N").Substring(0,6));
            string rootName=isFolder ? (linked ? Alias(source) : Path.GetFileName(root)) : "ТТН";
            if (String.IsNullOrWhiteSpace(rootName) || Ignore(rootName) || rootName.EndsWith(".") || rootName.EndsWith(" ")) rootName="Общие ТТН";
            folder=Path.Combine(run,rootName);
            if (isFolder) Walk(root,"",linked,new HashSet<string>(StringComparer.OrdinalIgnoreCase),0);
            else Add(root,linked ? ViaName(source,root) : Path.GetFileName(root),linked);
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
                    "ТТН-помощник Windows 1.2", "Источник: "+source,
                    "Готовых Excel: "+result.Copied, "Из ярлыков и папок-ярлыков: "+result.Linked,
                    "Встречено ярлыков: "+result.Links, "Проблемы: "+result.Errors, "Другие файлы пропущены: "+result.Skipped,
                    "Папка копий: "+(result.Folder ?? "не готова"), "", result.Summary(), "", "Детали:"
                };
                lines.AddRange(result.Notes);
                File.WriteAllLines(result.Report,lines,new UTF8Encoding(true));
            }
            return result;
        }
    }

    internal static class LocalCheck {
        // Test a real Shell shortcut on this PC without needing the company share.
        public static void Run(string sample, string temp) {
            if (!File.Exists(sample)) throw new IOException("Распакуйте ZIP полностью. Нужен файл Проверка.dat рядом с программой.");
            string work=Path.Combine(temp,"TTN-check-"+Guid.NewGuid().ToString("N").Substring(0,10));
            string input=Path.Combine(work,"РКХП");
            string shortcut=Path.Combine(work,"Общие ТТН.lnk");
            Directory.CreateDirectory(input);
            try {
                string book=Path.Combine(input,"ПРОВОЗ.xlsx");
                File.Copy(sample,book);
                var obj=new ShellLink();
                try {
                    ((IShellLinkW)obj).SetPath(input);
                    ((System.Runtime.InteropServices.ComTypes.IPersistFile)obj).Save(shortcut,true);
                } finally { Marshal.FinalReleaseComObject(obj); }
                var result=new Builder(shortcut,Path.Combine(work,"copies"),s=>{},()=>false).Run();
                if (result.Errors!=0 || result.Linked!=1 || result.Copied!=1 ||
                    !File.ReadAllBytes(book).SequenceEqual(File.ReadAllBytes(Path.Combine(result.Folder,"ПРОВОЗ.xlsx"))))
                    throw new IOException("Не удалось проверить копию Excel через ярлык. "+String.Join(" ",result.Notes.ToArray()));
            } finally { Directory.Delete(work,true); }
        }
    }

    internal sealed class MainWindow : Form {
        readonly TextBox path = new TextBox(), resultBox = new TextBox();
        readonly Label status=new Label();
        readonly Button choose=new Button(), shortcut=new Button(), check=new Button(), build=new Button(), cancel=new Button(), open=new Button(), copy=new Button(), site=new Button(), log=new Button();
        readonly Button locate=new Button(), summary=new Button();
        readonly Recovery recovery=new Recovery();
        volatile bool stop;
        Result result;
        bool busy;
        static readonly string Output=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"TTN-Helper");
        public MainWindow() {
            Text="ТТН — помощник Windows 1.2";
            StartPosition=FormStartPosition.CenterScreen;
            ClientSize=new Size(820,545); MinimumSize=new Size(690,460); AutoScroll=true;
            Font=new Font("Segoe UI",10F); BackColor=Color.FromArgb(239,244,240);
            var layout=new TableLayoutPanel { Dock=DockStyle.Top, AutoSize=true, Padding=new Padding(20), ColumnCount=1, RowCount=10 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            Controls.Add(layout);
            var heading=new Label { Text="Подготовка папки ТТН  ·  1.2",Font=new Font("Segoe UI",21F,FontStyle.Bold),ForeColor=Color.FromArgb(34,71,53),AutoSize=true };
            layout.Controls.Add(heading);
            layout.Controls.Add(new Label { Text="Перетащите сюда ярлык «Общие ТТН» с рабочего стола или выберите его кнопкой. Будут созданы локальные копии Excel. Оригиналы останутся без изменений.", AutoSize=true, MaximumSize=new Size(715,0),Margin=new Padding(3,8,3,14) });
            layout.Controls.Add(new Label { Text="1. Папка, Excel или ярлык Windows (.lnk)",AutoSize=true });
            var row=new TableLayoutPanel { Dock=DockStyle.Top,ColumnCount=3,AutoSize=true,RowCount=1 };
            row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,104)); row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,156));
            path.Dock=DockStyle.Fill; path.Margin=new Padding(0,5,8,5); row.Controls.Add(path);
            choose.Text="Папка…"; choose.AutoSize=true; choose.Dock=DockStyle.Fill; choose.Click+=(s,e)=>Choose(); row.Controls.Add(choose);
            shortcut.Text="Выбрать ярлык…"; shortcut.AutoSize=true; shortcut.Dock=DockStyle.Fill;
            shortcut.Click+=(s,e)=>{
                using(var dialog=new OpenFileDialog { Title="Выберите ярлык или Excel", Filter="Ярлыки и Excel|*.lnk;*.xls;*.xlsx|Все файлы|*.*", DereferenceLinks=false, Multiselect=false, RestoreDirectory=true }) {
                    if (dialog.ShowDialog(this)==DialogResult.OK) path.Text=dialog.FileName;
                }
            };
            row.Controls.Add(shortcut); layout.Controls.Add(row);
            AllowDrop=true;
            DragEnter+=(s,e)=>{e.Effect=!busy && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;};
            DragDrop+=(s,e)=>{
                if (busy) return;
                var files=e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files!=null && files.Length==1) path.Text=files[0];
                else status.Text="Перетащите одну папку, один ярлык или один Excel.";
            };
            path.TextChanged+=(s,e)=>{
                if (busy) return;
                recovery.Folders.Clear(); locate.Enabled=summary.Enabled=false; result=null; open.Enabled=copy.Enabled=site.Enabled=log.Enabled=false;
                resultBox.Clear(); status.Text="Нажмите «Подготовить папку».";
            };
            var action=new FlowLayoutPanel { AutoSize=true,Dock=DockStyle.Fill,WrapContents=false,Margin=new Padding(0,8,0,6) };
            build.Text="2. Подготовить папку"; build.AutoSize=true; build.BackColor=Color.FromArgb(44,110,80); build.ForeColor=Color.White; build.FlatStyle=FlatStyle.Flat; build.Padding=new Padding(8,3,8,3); build.Click+=(s,e)=>Start(); action.Controls.Add(build);
            cancel.Text="Остановить";cancel.AutoSize=true;cancel.Enabled=false;cancel.Click+=(s,e)=>{stop=true;status.Text="Останавливаем после текущей операции…";};action.Controls.Add(cancel);
            check.Text="Самопроверка";check.AutoSize=true;check.Click+=(s,e)=>{
                if(busy) return;
                try {
                    LocalCheck.Run(Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"Проверка.dat"),Output);
                    status.Text="Самопроверка пройдена. Локальный ярлык и копия Excel работают. Теперь выберите рабочую папку или ярлык.";
                } catch(Exception ex) { status.Text="Самопроверка не прошла. "+ex.Message; }
            };
            action.Controls.Add(check);
            layout.Controls.Add(action);
            status.Text="Если возникнут проблемы, нажмите «Самопроверка». Для неё сеть не нужна.";status.AutoSize=true;status.MaximumSize=new Size(715,0);status.Margin=new Padding(3,5,3,7);layout.Controls.Add(status);
            resultBox.ReadOnly=true;resultBox.Dock=DockStyle.Fill;resultBox.Text="Здесь появится путь к готовой папке.";layout.Controls.Add(resultBox);
            var links=new FlowLayoutPanel { AutoSize=true,Dock=DockStyle.Fill,WrapContents=true };
            foreach (Button b in new[]{open,copy,site,log}) { b.AutoSize=true;b.Padding=new Padding(3);b.Enabled=false;links.Controls.Add(b); }
            open.Text="Открыть папку";open.Click+=(s,e)=>Launch(result.Folder);
            copy.Text="Скопировать путь";copy.Click+=(s,e)=>{try { Clipboard.SetText(result.Folder); status.Text="Путь скопирован. Вставьте его в адресную строку окна выбора папки на сайте."; } catch(Exception ex){MessageBox.Show(ex.Message);} };
            site.Text="Открыть сайт";site.Click+=(s,e)=>Launch("https://alena-ttn-assistant.streamlit.app/");
            log.Text="Отчёт";log.Click+=(s,e)=>Launch(result.Report);
            layout.Controls.Add(links);
            layout.Controls.Add(new Label { Text="3. В приложении нажмите «Выбрать папку с ТТН» и укажите готовую папку. После изменений исходников подготовьте её заново.",AutoSize=true,MaximumSize=new Size(715,0),Margin=new Padding(3,9,3,5) });
            var help=new FlowLayoutPanel { Dock=DockStyle.Top,AutoSize=true,WrapContents=true };
            locate.Text="Указать папку оригиналов…"; locate.AutoSize=true;locate.Enabled=false;
            locate.Click+=(s,e)=>Locate();help.Controls.Add(locate);
            summary.Text="Скопировать сводку без путей"; summary.AutoSize=true;summary.Enabled=false;
            summary.Click+=(s,e)=>{try { Clipboard.SetText(result.Summary()); status.Text="Сводка скопирована без имён и путей. Вставьте её в сообщение."; } catch(Exception ex){MessageBox.Show(ex.Message);} };
            help.Controls.Add(summary);layout.Controls.Add(help);
            FormClosing+=(s,e)=>{if(busy){e.Cancel=true;stop=true;status.Text="Дождитесь остановки текущей операции."; }};
        }
        void Launch(string value) {
            try { Process.Start(new ProcessStartInfo(value){UseShellExecute=true}); }
            catch(Exception ex){MessageBox.Show(ex.Message,"Не удалось открыть");}
        }
        void Choose() {
            using(var dlg=new FolderBrowserDialog {Description="Выберите общую папку с ТТН, включая сетевую",ShowNewFolderButton=false}) {
                if (path.Text.Length>0 && !path.Text.EndsWith(".lnk",StringComparison.OrdinalIgnoreCase) && Directory.Exists(path.Text)) dlg.SelectedPath=path.Text;
                if(dlg.ShowDialog(this)==DialogResult.OK) path.Text=dlg.SelectedPath;
            }
        }
        void Locate() {
            if(busy || result==null || result.FirstMissing==null) return;
            string missing=result.FirstMissing;
            string parent=Path.GetDirectoryName(missing);
            using(var dlg=new FolderBrowserDialog { Description="Где сейчас находится "+Path.GetFileName(missing)+"? Выберите папку с этим файлом.",ShowNewFolderButton=false }) {
                if(dlg.ShowDialog(this)!=DialogResult.OK) return;
                string file=Path.Combine(dlg.SelectedPath,Path.GetFileName(missing));
                if(!File.Exists(file)) {MessageBox.Show("В выбранной папке нет доступного файла "+Path.GetFileName(missing)+".");return;}
                string msg="Старое расположение: "+parent+Environment.NewLine+"Новое расположение: "+dlg.SelectedPath+
                    Environment.NewLine+Environment.NewLine+"Для недоступных книг из этой папки будут использованы файлы с точно такими же именами. Убедитесь, что это нужные оригиналы. Ярлыки не изменятся. Повторить подготовку?";
                if(MessageBox.Show(this,msg,"Подтвердите замену папки",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)!=DialogResult.Yes) return;
                recovery.Folders[parent]=dlg.SelectedPath;
                Start();
            }
        }
        void Start() {
            if (busy) return;
            string source=path.Text.Trim().Trim('"');
            if (source.Length==0) {MessageBox.Show("Укажите папку с ТТН.");return;}
            busy=true;stop=false;result=null;locate.Enabled=summary.Enabled=false;
            path.Enabled=choose.Enabled=shortcut.Enabled=check.Enabled=build.Enabled=false;cancel.Enabled=true;
            open.Enabled=copy.Enabled=site.Enabled=log.Enabled=false;
            resultBox.Text=""; status.Text="Ищу шаблоны и цели ярлыков…";
            var thread=new Thread(()=>{
                Builder builder=null;
                try {
                    builder=new Builder(source,Output, msg=>BeginInvoke((Action)(()=>{if(!stop)status.Text=msg;})),()=>stop,recovery);
                    Result r=builder.Run();
                    BeginInvoke((Action)(()=>Finish(r,null)));
                } catch(Exception ex) {
                    var r=builder==null || ex is OperationCanceledException?null:builder.Diagnostics;
                    if(r!=null && r.Errors==0) r.Errors++;
                    BeginInvoke((Action)(()=>Finish(r,ex)));
                }
            });
            thread.IsBackground=true;thread.SetApartmentState(ApartmentState.STA);thread.Start();
        }
        void Finish(Result r,Exception ex) {
            busy=false;path.Enabled=choose.Enabled=shortcut.Enabled=check.Enabled=build.Enabled=true;cancel.Enabled=false;
            result=r;
            summary.Enabled=r!=null;
            locate.Enabled=r!=null && r.FirstMissing!=null;
            if(ex!=null) {
                status.Text=ex is OperationCanceledException?"Остановлено. Подготовьте папку снова.":"Не удалось подготовить папку: "+ex.Message;
                return;
            }
            log.Enabled=true;
            status.Text="Готовых Excel: "+r.Copied+" | Ярлыков: "+r.Links+" | Excel через ярлыки: "+r.Linked+" | Проблемы: "+r.Errors+(r.Errors>0?". Откройте отчёт, если ожидали больше файлов.":"");
            if(r.Restored>0) status.Text+=" Восстановлено путей: "+r.Restored+". Сверьте копии.";
            if(r.Copied==0) {
                resultBox.Text="Откройте «Отчёт» для подробностей.";
                if (r.Links>0) status.Text="Ярлыков: "+r.Links+". Нет доступных Excel. Проверьте, открывается ли один из ярлыков на этом ПК. Если нет, нужен исходный файл или доступ к его папке.";
                else status.Text="Нет доступных XLS/XLSX. Убедитесь, что выбрана папка с Excel, и откройте отчёт.";
                if(locate.Enabled) status.Text+=" Если файлы переместили, нажмите «Указать папку оригиналов…».";
                return;
            }
            if(r.Links>0 && r.Linked==0) status.Text+=" Все копии получены напрямую. По ярлыкам не получено ни одной книги.";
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
