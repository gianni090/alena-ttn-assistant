using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using AlenaTTN;

static class TestHelper {
    static void Check(bool ok,string text) { if(!ok) throw new Exception(text); }
    static void Link(string path,string target) {
        object w=null, l=null;
        try {
            var t=Type.GetTypeFromProgID("WScript.Shell",true);
            w=Activator.CreateInstance(t);
            l=t.InvokeMember("CreateShortcut",BindingFlags.InvokeMethod,null,w,new object[]{path});
            l.GetType().InvokeMember("TargetPath",BindingFlags.SetProperty,null,l,new object[]{target});
            l.GetType().InvokeMember("Save",BindingFlags.InvokeMethod,null,l,null);
        } finally {
            if(l!=null) Marshal.FinalReleaseComObject(l);
            if(w!=null) Marshal.FinalReleaseComObject(w);
        }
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
            Link(Path.Combine(input,"Нет файла.lnk"),Path.Combine(originals,"Missing.xls"));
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
            Console.WriteLine("PASS: real Windows shortcuts, directory links, cyclic links, broken links, duplicate names, originals, cancellation.");
        } finally { Directory.Delete(basePath,true); }
    }
}
