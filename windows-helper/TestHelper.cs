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
            Console.WriteLine("PASS: real Windows shortcuts, directory links, cyclic links, broken links, duplicate names, originals, cancellation.");
        } finally { Directory.Delete(basePath,true); }
    }
}
