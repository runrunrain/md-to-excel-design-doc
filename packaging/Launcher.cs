// The console shim shares the GUI's engine. Update helpers run from an isolated copy
// so Windows can atomically replace the installed executable after it exits.
using System;
using System.IO;
using System.Text;
using System.Linq;
using System.Diagnostics;
using System.Windows.Forms;

class Launcher {
    static string Quote(string s) {
        var b=new StringBuilder("\""); int n=0;
        foreach(char c in s) {
            if(c=='\\'){n++;continue;}
            b.Append('\\', c=='"' ? n*2+1 : n); n=0; b.Append(c);
        }
        b.Append('\\',n*2);return b.Append('"').ToString();
    }
    static int Main(string[] args) {
        Console.OutputEncoding=new UTF8Encoding(false);
        bool gui=args.Length>0 && args[0]=="--gui-maintenance";
        if(gui) args=args.Skip(1).ToArray();
        string home=AppDomain.CurrentDomain.BaseDirectory;
        string app=Path.Combine(home,"MD-to-Excel.exe");
        string tmp=Path.Combine(Path.GetTempPath(),"mdxlsx-"+Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(tmp);
            string run=app, report=Path.Combine(tmp,"reply.txt");
            if(args.Length>=2 && args[0]=="update" && (args[1]=="apply" || args[1]=="rollback")){
                run=Path.Combine(tmp,"worker.exe"); File.Copy(app,run);
            }
            string[] command=new string[]{"--cli-worker",app,report}.Concat(args).ToArray();
            var start=new ProcessStartInfo(run,string.Join(" ",command.Select(Quote).ToArray()));
            start.UseShellExecute=false;
            using(var child=Process.Start(start)){
                child.WaitForExit();
                string text=File.Exists(report)?File.ReadAllText(report,Encoding.UTF8):"Converter exited without a response.";
                if(gui){
                    if(child.ExitCode!=0) MessageBox.Show(text,"版本管理",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                    Process.Start(app);
                } else {Console.Write(text);}
                return child.ExitCode;
            }
        }catch(Exception e){if(gui)MessageBox.Show(e.Message,"版本管理");else Console.Error.WriteLine(e.Message);return 1;}
        finally{try{Directory.Delete(tmp,true);}catch(IOException){}}
    }
}
