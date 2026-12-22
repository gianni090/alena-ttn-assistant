using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using AlenaTTN;

static class TestHelper {
    static void Check(bool ok,string text) { if(!ok) throw new Exception(text); }
    static void Link(string path,string target) {
        Console.WriteLine("Create .lnk: "+Path.GetFileName(path));
        var obj=new ShellLink();
        try {
            ((IShellLinkW)obj).SetPath(target);
            ((System.Runtime.InteropServices.ComTypes.IPersistFile)obj).Save(path,true);
            Check(File.Exists(path),"Unable to create test shortcut");
        } finally { Marshal.FinalReleaseComObject(obj); }
    }
    // Reproduce an exported shortcut with a stale profile path and an intact
    // relative path. The workbook is outside the directory being scanned.
    static void Portable(string dest,string old,string relative,bool directory) {
        using(var w=new BinaryWriter(File.Create(dest))) {
            w.Write(76);
            w.Write(new Guid("00021401-0000-0000-C000-000000000046").ToByteArray());
            w.Write(0x02000288); w.Write(directory?16:32);
            w.Write(new byte[32]); w.Write(1); w.Write(new byte[12]);
            w.Write((ushort)relative.Length); w.Write(System.Text.Encoding.Unicode.GetBytes(relative));
            w.Write(788); w.Write(0xA0000001u);
            byte[] narrow=new byte[260],wide=new byte[520];
            System.Text.Encoding.ASCII.GetBytes(old).CopyTo(narrow,0);
            System.Text.Encoding.Unicode.GetBytes(old).CopyTo(wide,0);
            w.Write(narrow); w.Write(wide); w.Write(0);
        }
    }
    static void Relocated(string temp,string output,string sample) {
        string key="Pack-"+Guid.NewGuid().ToString("N").Substring(0,8);
        string moved=Path.Combine(temp,"Загрузки",key);
        string folder=Path.Combine(moved,"Ярлыки"), data=Path.Combine(moved,"Books");
        Directory.CreateDirectory(folder);Directory.CreateDirectory(data);
        string real=Path.Combine(data,"Order.xlsx");
        File.Copy(sample,real);
        string entry=Path.Combine(folder,"Поставка - Ярлык.lnk");
        string stale=@"%USERPROFILE%\"+key+@"\Books\Order.xlsx";
        Portable(entry,stale,@"..\Books\Order.xlsx",false);
        var original=File.ReadAllBytes(entry);
        var batch=new Builder(folder,output,s=>{},()=>false).Run();
        Console.WriteLine("Moved set: linked="+batch.Linked+", errors="+batch.Errors);
        Check(batch.Linked==1 && batch.Copied==1 && batch.Errors==0,"Moved workbook with a valid saved relative path was missed");
        Check(Convert.ToBase64String(File.ReadAllBytes(Path.Combine(batch.Folder,"Поставка.xlsx")))==Convert.ToBase64String(File.ReadAllBytes(sample)),"Relocated content changed");
        Check(Convert.ToBase64String(original)==Convert.ToBase64String(File.ReadAllBytes(entry)),"Shortcut was rewritten");
        var one=new Builder(entry,output,s=>{},()=>false).Run();
        Check(one.Copied==1 && one.Linked==1,"Single relocated shortcut");
        string directoryLink=Path.Combine(moved,"Общая папка.lnk");
        Portable(directoryLink,@"%USERPROFILE%\"+key+@"\Books",@".\Books",true);
        var dir=new Builder(directoryLink,output,s=>{},()=>false).Run();
        Check(dir.Copied==1 && dir.Linked==1,"Relocated directory shortcut");
        Console.WriteLine("PASS: relocated file, standalone link, directory link, original bytes.");
    }
    [STAThread] public static void Main() {
        string basePath=Path.Combine(Path.GetTempPath(),"TTN-test-"+Guid.NewGuid().ToString("N").Substring(0,8));
        string input=Path.Combine(basePath,"Общие ТТН"), originals=Path.Combine(basePath,"Оригиналы");
        string output=Path.Combine(basePath,"output");
        Directory.CreateDirectory(input); Directory.CreateDirectory(originals);
        try {
            string real=Path.Combine(input,"Деметра ПРОВОЗ.xlsx");
            File.WriteAllBytes(real,new byte[]{1,2,3});
            string ext=Path.Combine(originals,"Рудов.xls");
            File.WriteAllBytes(ext,new byte[]{4,5,6});
            File.WriteAllBytes(Path.Combine(originals,"Декларация.xlsx"),new byte[]{7,8,9});
            Link(Path.Combine(input,"Рудов ПРОВОЗ.lnk"),ext);
            Link(Path.Combine(input,"РКХП.lnk"),originals);
            Link(Path.Combine(originals,"Цикл.lnk"),input);
            string missing=Path.Combine(originals,"Missing.xls");
            File.WriteAllBytes(missing,new byte[]{10});
            Link(Path.Combine(input,"Нет файла.lnk"),missing);
            File.Delete(missing);
            Link(Path.Combine(input,"Деметра ПРОВОЗ.xlsx.lnk"),Path.Combine(originals,"Декларация.xlsx"));
            File.WriteAllBytes(Path.Combine(input,"~$temp.xlsx"),new byte[]{1});
            File.WriteAllBytes(Path.Combine(input,"Пустой.xlsx"),new byte[0]);
            var r=new Builder(input,output,s=>{},()=>false).Run();
            Check(r.Copied==5,"Expected 5 actual copies, got "+r.Copied);
            Check(r.Linked==4,"Expected 4 copies via links, got "+r.Linked);
            Check(r.Links==5,"Expected 5 encountered shortcuts, got "+r.Links);
            Check(r.Errors>=3,"Expected broken shortcut, cycle and empty workbook warnings");
            Check(File.ReadAllBytes(Path.Combine(r.Folder,"Рудов ПРОВОЗ.xls"))[0]==4,"Alias failed");
            Check(File.ReadAllBytes(Path.Combine(r.Folder,"РКХП","Декларация.xlsx"))[0]==7,"Linked folder failed");
            Check(File.ReadAllBytes(real)[0]==1,"Original modified");
            Check(Directory.GetFiles(r.Folder,"*.lnk",SearchOption.AllDirectories).Length==0,"Raw shortcut copied");
            Check(Directory.GetFiles(r.Folder,"*.xlsx",SearchOption.AllDirectories).Length==3,"Collision or extension failed");
            Check(File.Exists(r.Report),"Report missing");
            var second=new Builder(input,output,s=>{},()=>false).Run();
            Check(second.Folder!=r.Folder,"Snapshots overwrite each other");
            bool stopped=false;
            try { new Builder(input,output,s=>{},()=>true).Run(); } catch(OperationCanceledException) { stopped=true; }
            Check(stopped,"Cancellation failed");
            // The desktop shortcut itself is the input, outside the folder.
            string desktopTarget=Path.Combine(basePath,"Сетевой раздел");
            Directory.CreateDirectory(desktopTarget);
            File.Copy(ext,Path.Combine(desktopTarget,"ПРОВОЗ.xls"));
            string desktop=Path.Combine(basePath,"Общие ТТН - ярлык.lnk");
            Link(desktop,desktopTarget);
            var direct=new Builder("\""+desktop+"\"",output,s=>{},()=>false).Run();
            Check(direct.Copied==1 && direct.Linked==1 && direct.Links==1,"Desktop folder shortcut as input");
            Check(File.Exists(Path.Combine(direct.Folder,"ПРОВОЗ.xls")),"Desktop shortcut content");
            Console.WriteLine("PASS: desktop shortcut directly as root.");
            string single=Path.Combine(basePath,"Единственная ТТН.lnk");
            Link(single,ext);
            var viaFile=new Builder(single,output,s=>{},()=>false).Run();
            Check(viaFile.Copied==1 && viaFile.Linked==1 && viaFile.Links==1,"Direct XLS shortcut");
            Check(File.Exists(Path.Combine(viaFile.Folder,"Единственная ТТН.xls")),"Direct shortcut alias");
            Console.WriteLine("PASS: single workbook shortcut directly as root.");
            var singleBook=new Builder(ext,output,s=>{},()=>false).Run();
            Check(singleBook.Copied==1 && singleBook.Links==0,"Direct workbook failed");
            bool missingRejected=false;
            try { new Builder(Path.Combine(input,"Нет файла.lnk"),output,s=>{},()=>false).Run(); }
            catch(IOException) { missingRejected=true; }
            Check(missingRejected,"Broken root link was accepted");
            string txt=Path.Combine(basePath,"Неподдерживаемый.txt");
            File.WriteAllText(txt,"only data");
            string unsupported=Path.Combine(basePath,"Другой ярлык.lnk");
            Link(unsupported,txt);
            bool unsupportedRejected=false;
            try { new Builder(unsupported,output,s=>{},()=>false).Run(); }
            catch(IOException) { unsupportedRejected=true; }
            Check(unsupportedRejected,"Non-workbook root was accepted");
            LocalCheck.Run(Path.GetFullPath(@"demo_forms\provoz.xlsx"),basePath);
            Console.WriteLine("PASS: offline self-test with real XLSX, unsupported and missing targets.");
            // Simulate a laptop folder of shortcuts to actual workbooks plus a stale shortcut.
            string laptop=Path.Combine(basePath,"ТТН на ноутбуке");
            Directory.CreateDirectory(laptop);
            string laptopBooks=Path.Combine(basePath,"Книги на ноутбуке");
            Directory.CreateDirectory(laptopBooks);
            string sample=Path.GetFullPath(@"demo_forms\provoz.xlsx");
            for(int i=1;i<=25;i++) {
                string original=Path.Combine(laptopBooks,"Книга "+i+".xlsx");
                File.Copy(sample,original);
                Link(Path.Combine(laptop,"РКХП "+i+".xlsx - Ярлык.lnk"),original);
            }
            Link(Path.Combine(laptop,"Из мессенджера.lnk"),missing);
            var batch=new Builder(laptop,output,s=>{},()=>false).Run();
            Check(batch.Links==26 && batch.Copied==25 && batch.Linked==25 && batch.Errors==1,"Unexpected laptop folder counts");
            Check(File.ReadAllText(batch.Report).Contains("Из мессенджера.lnk"),"Missing target not reported");
            for(int i=1;i<=25;i++) {
                Check(Convert.ToBase64String(File.ReadAllBytes(Path.Combine(batch.Folder,"РКХП "+i+".xlsx")))==Convert.ToBase64String(File.ReadAllBytes(sample)),"Content changed in laptop batch");
            }
            Console.WriteLine("PASS: laptop folder, 25 of 25 real XLSX copies identical, one dead link reported.");
            Relocated(basePath,output,sample);
            using(var form=new MainWindow()) {
                form.Show();
                System.Windows.Forms.Application.DoEvents();
                Check(form.AllowDrop && form.Text.Contains("1.1"),"Window or drag/drop initialization failed");
                var flags=BindingFlags.Instance | BindingFlags.NonPublic;
                var box=(System.Windows.Forms.TextBox)typeof(MainWindow).GetField("path",flags).GetValue(form);
                var button=(System.Windows.Forms.Button)typeof(MainWindow).GetField("build",flags).GetValue(form);
                var copy=(System.Windows.Forms.Button)typeof(MainWindow).GetField("copy",flags).GetValue(form);
                var fileData=new System.Windows.Forms.DataObject(System.Windows.Forms.DataFormats.FileDrop,new string[]{desktop});
                var args=new System.Windows.Forms.DragEventArgs(fileData,0,0,0,System.Windows.Forms.DragDropEffects.Copy,System.Windows.Forms.DragDropEffects.Copy);
                typeof(System.Windows.Forms.Control).GetMethod("OnDragDrop",flags).Invoke(form,new object[]{args});
                Check(box.Text==desktop && button.Visible && button.Enabled,"Desktop drag event failed");
                button.PerformClick();
                var until=DateTime.UtcNow.AddSeconds(12);
                while(!button.Enabled && DateTime.UtcNow<until) {
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(25);
                }
                Check(copy.Enabled && copy.Visible,"Window could not finish preparation");
                var result=(Result)typeof(MainWindow).GetField("result",flags).GetValue(form);
                Check(result.Linked==1 && result.Copied==1 && File.Exists(Path.Combine(result.Folder,"ПРОВОЗ.xls")),"UI result failed");
                Console.WriteLine("PASS: Windows Forms launch, drag input, background preparation, copy ready.");
                form.Close();
            }
            Console.WriteLine("PASS: real Windows shortcuts, directory links, cyclic links, broken links, duplicate names, originals, cancellation.");
        } finally { Directory.Delete(basePath,true); }
    }
}
