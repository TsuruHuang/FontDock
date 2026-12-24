using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using System.Reflection;
using System.Windows.Forms;

internal static partial class Review
{
    const string CN="Yu Mincho", EN="Times New Roman";
    static Assembly dll;
    static Type T(string name){ return dll.GetType("FontDock."+name,true); }
    static object Create(string name){ return Activator.CreateInstance(T(name),true); }
    static void Check(bool ok,string label){ if(!ok) throw new Exception(label); }
    static void Log(string note){Console.WriteLine(note);}
    static object Preferred(string c,string e){
        var f=Create("Favorite");
        T("Favorite").GetProperty("Chinese").SetValue(f,c,null);
        T("Favorite").GetProperty("English").SetValue(f,e,null);
        return f;
    }
    static string Apply(object app,string host,string c=CN,string e=EN){
        return (string)T("OfficeFonts").GetMethod("Apply").Invoke(null,new object[]{host,app,Preferred(c,e)});
    }
    static void Capture(object app,string host,string c,string e){
        var f=T("OfficeFonts").GetMethod("Capture").Invoke(null,new object[]{host,app});
        string actualC=(string)T("Favorite").GetProperty("Chinese").GetValue(f,null),actualE=(string)T("Favorite").GetProperty("English").GetValue(f,null);
        Check(actualC==c && actualE==e,"capture "+actualC+" / "+actualE);
    }
    [STAThread] static int Main(string[] args){
        Console.OutputEncoding=new System.Text.UTF8Encoding(false);
        try{
            dll=Assembly.LoadFrom(Path.GetFullPath(args[0]));
            Check(dll.GetName().Version>=new Version(1,2,1,0),"old DLL");
            if(args[1]=="UI"){Ui();return 0;}
            string host=args[1];
            Check(!Process.GetProcessesByName(host).Any(),"Close "+host+" before running isolated integration tests.");
            string prog=host=="WINWORD"?"Word":host=="EXCEL"?"Excel":"PowerPoint";
            dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID(prog+".Application"));
            Func<int> count=()=>host=="WINWORD"?app.Documents.Count:host=="EXCEL"?app.Workbooks.Count:app.Presentations.Count;
            Check(count()==0,"unrelated documents");
            try{
                bool connected=false;
                foreach(dynamic addIn in app.COMAddIns)
                    if(addIn.ProgId=="FontDock.Connect"){connected=addIn.Connect;break;}
                Log(prog+" "+app.Version+" build "+app.Build+" connected="+connected+" | test DLL "+dll.GetName().Version);
                if(args.Contains("-installed"))Check(connected,"COM addin not connected");
                if(host=="WINWORD")Word((object)app);
                if(host=="POWERPNT")PowerPoint((object)app);
                if(host=="EXCEL")Excel((object)app);
            }finally{if(count()==0)app.Quit();}
            return 0;
        }catch(Exception e){Console.Error.WriteLine("FAIL "+e.GetBaseException().Message+" "+e.GetBaseException().StackTrace);return 1;}
    }

    static void Word(dynamic app){
        dynamic doc=app.Documents.Add();
        try{
            doc.Content.Text="中文ABC后文";
            doc.Content.Font.NameAscii="Arial";doc.Content.Font.NameFarEast="SimSun";
            doc.Range(0,2).Font.Bold=1;doc.Range(2,5).Font.Italic=1;
            doc.Range(0,5).Select(); Apply((object)app,"WINWORD");
            Capture((object)app,"WINWORD",CN,EN);
            Check(doc.Range(0,2).Font.Bold!=0 && doc.Range(2,5).Font.Italic!=0 && doc.Range(5,7).Font.NameAscii=="Arial","Word styles");
            Check(doc.Undo(1) && doc.Range(0,5).Font.NameAscii=="Arial" && doc.Range(0,5).Font.NameFarEast!=CN,"Word undo");
            doc.Range(0,5).Select();Apply((object)app,"WINWORD",CN,"");
            Capture((object)app,"WINWORD",CN,"Arial");
            Apply((object)app,"WINWORD","","Georgia");Capture((object)app,"WINWORD",CN,"Georgia");
            doc.Range(1,1).Select();Apply((object)app,"WINWORD");app.Selection.TypeText("中A");
            Check(doc.Range(1,3).Font.NameAscii==EN && doc.Range(1,3).Font.NameFarEast==CN,"insert");
            Log("PASS Word selection, styles, undo, one language, insertion, capture");
        }finally{doc.Close(0);}
    }

    static void PowerPoint(dynamic app){
        dynamic doc=app.Presentations.Add(-1);
        try{
            dynamic s=doc.Slides.Add(1,12);app.ActiveWindow.View.GotoSlide(1);
            for(int i=1;i<=3;i++){
                dynamic t=s.Shapes.AddTextbox(1,20,i*75,220,60);t.Name="text"+i;
                dynamic txt=t.TextFrame.TextRange;txt.Text="中文ABC后文";txt.Font.NameAscii="Arial";txt.Font.NameFarEast="SimSun";
            }
            dynamic one=s.Shapes.Item(1).TextFrame.TextRange;one.Characters(1,5).Select();
            Apply((object)app,"POWERPNT"); Capture((object)app,"POWERPNT",CN,EN);
            Check(one.Characters(6,2).Font.NameAscii=="Arial","PPT text range");
            dynamic group=s.Shapes.Range(new object[]{"text1","text2","text3"}).Group();
            group.Select();Apply((object)app,"POWERPNT","SimHei","Verdana");
            Func<int,string> latin=i=>group.GroupItems.Item(i).TextFrame.TextRange.Font.NameAscii;
            Check(latin(1)=="Verdana" && latin(2)=="Verdana" && latin(3)=="Verdana","group");
            group.GroupItems.Item(1).Select(); Apply((object)app,"POWERPNT");
            Check(latin(1)==EN && latin(2)=="Verdana" && latin(3)=="Verdana","child selection");
            Capture((object)app,"POWERPNT",CN,EN);
            group.GroupItems.Item(2).Select(0);Apply((object)app,"POWERPNT","SimSun","Arial");
            Check(latin(1)=="Arial" && latin(2)=="Arial" && latin(3)=="Verdana","two children");
            dynamic table=s.Shapes.AddTable(2,2,300,40,360,170);
            Func<int,int,dynamic> tx=(r,c)=>table.Table.Cell(r,c).Shape.TextFrame.TextRange;
            for(int i=1;i<=2;i++)for(int j=1;j<=2;j++)tx(i,j).Text="中文ABC后文";
            table.Select();Apply((object)app,"POWERPNT");
            for(int i=1;i<=2;i++)for(int j=1;j<=2;j++)
                Check(tx(i,j).Font.NameAscii==EN && tx(i,j).Font.NameFarEast==CN,"whole table");
            table.Table.Rows.Item(2).Select();Apply((object)app,"POWERPNT","SimSun","Arial");
            Check(tx(2,1).Font.NameAscii=="Arial" && tx(2,2).Font.NameAscii=="Arial" && tx(1,2).Font.NameAscii==EN && tx(1,1).Font.NameAscii==EN,"table row");
            table.Table.Cell(2,2).Select();Apply((object)app,"POWERPNT");
            Check(tx(2,2).Font.NameAscii==EN && tx(2,1).Font.NameAscii=="Arial","single cell");
            tx(2,1).Characters(1,5).Select();Apply((object)app,"POWERPNT");
            Check(tx(2,1).Characters(1,5).Font.NameAscii==EN && tx(2,1).Characters(6,2).Font.NameAscii=="Arial","table text");
            Log("PASS PowerPoint text, whole group, one/two children, whole table, row, cell, partial text, capture");
        }finally{doc.Saved=-1;doc.Close();}
    }

    static void CheckMixedFonts(ZipArchive zip, XElement first, XNamespace ns, string id){
        string baseFont;
        using(var sheet=zip.GetEntry("xl/worksheets/sheet1.xml").Open())
        using(var styles=zip.GetEntry("xl/styles.xml").Open()){
            var cell=XDocument.Load(sheet).Descendants(ns+"c").First(x=>(string)x.Attribute("r")=="A1");
            var style=XDocument.Load(styles).Root;
            int xf=(int?)cell.Attribute("s")??0;
            int font=(int)style.Element(ns+"cellXfs").Elements(ns+"xf").ElementAt(xf).Attribute("fontId");
            baseFont=(string)style.Element(ns+"fonts").Elements(ns+"font").ElementAt(font).Element(ns+"name").Attribute("val");
        }
        var runs=first.Elements(ns+"r").ToList();
        string expected="简体123 ABC中文!";
        int offset=0;
        foreach(var run in runs){
            string face=(string)run.Descendants(ns+"rFont").Attributes("val").FirstOrDefault()??baseFont;
            foreach(char ch in run.Element(ns+"t").Value){
                bool latin=offset>=2 && offset<9;
                Check(latin ? face==EN : (face=="等线" || face=="DengXian"),"font "+id+" at "+offset+" "+face);
                offset++;
            }
        }
        Check(offset==expected.Length,"missing rich text "+id);
    }

    static void Excel(dynamic app){
        app.DisplayAlerts=false;
        string root=Path.GetFullPath("work");
        Directory.CreateDirectory(root);
        int handled=0,protectedCells=0;
        foreach(string line in File.ReadAllLines("ExcelCases.csv").Skip(1)){
            string[] fields=line.Trim('"').Split(new[]{"\",\""},StringSplitOptions.None);
            string mode=fields[1],value=fields[2],original=fields[3],c=fields[4],e=EN;
            // The other four rows are historical direct-Excel controls; do not replay unsafe calls.
            if(mode!="plugin" && mode!="cn-only" && mode!="en-only")continue;
            if(mode=="cn-only")e="";
            if(mode=="en-only")c="";
            string path=Path.Combine(root,"test-"+Guid.NewGuid().ToString("N")+".xlsx");
            bool skipped=false;
            dynamic book=app.Workbooks.Add(-4167);
            try{
                dynamic cell=book.Worksheets[1].Range["A1"];
                if(original!="default")cell.Font.Name=original;
                cell.Value2=value;cell.Select();
                string name=cell.Font.Name;
                book.SaveAs(path,51);
                string msg=Apply((object)app,"EXCEL",c,e);
                skipped=msg!=null;
                if(skipped){
                    Check(msg.Contains("保留") && cell.Font.Name==name && book.Saved,"skip must be untouched "+fields[0]);
                    protectedCells++;
                }else{
                    handled++;
                    if(fields[0]=="22")Capture((object)app,"EXCEL",CN,EN);
                }
                if(fields[0]=="2" || fields[0]=="18")Check(skipped,"missing protection");
                if(new[]{"8","9","10","11","19","22"}.Contains(fields[0]))Check(!skipped,"unexpected skip "+fields[0]);
                book.Save();
            }finally{book.Close(false);}
            try{
                using(var zip=ZipFile.OpenRead(path))
                using(var ss=zip.GetEntry("xl/sharedStrings.xml").Open()){
                    XNamespace ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    var first=XDocument.Load(ss).Descendants(ns+"si").First();
                    if(fields[0]=="8")CheckMixedFonts(zip,first,ns,fields[0]);
                    if(fields[0]=="19")Check(first.Descendants(ns+"rFont").Any(x=>(string)x.Attribute("val")=="Calibri"),"original Chinese run");
                    Check(string.Concat(first.Descendants(ns+"t").Select(x=>x.Value))==value,"file text "+fields[0]);
                }
                dynamic copy=app.Workbooks.Open(path,0,true);
                try {
                    dynamic read=copy.Worksheets[1].Range["A1"];
                    Check(read.Value2==value,"reopen "+fields[0]);
                    if(fields[0]=="22") Check(read.Characters[1,1].Font.Name==CN && read.Characters[3,1].Font.Name==EN,"saved mixed runs");
                    if(fields[0]=="19") Check(read.Characters[3,1].Font.Name==EN && read.Characters[1,1].Font.Name!=EN,"English only");
                }finally{copy.Close(false);}
                if(skipped)
                {
                    var retry=app.Workbooks.Open(path,0,false);
                    try{
                        dynamic cell=retry.Worksheets[1].Range["A1"];cell.Select();
                        var method=T("OfficeFonts").GetMethod("ApplyExcel",BindingFlags.NonPublic|BindingFlags.Static);
                        foreach(bool? use in new bool?[]{null,false,true}){
                            bool asked=false;
                            Func<string,bool?> decision=message=>{asked=true;return use;};
                            string alert=(string)method.Invoke(null,new object[]{app,Preferred(c,e),decision});
                            Check(asked && alert==null,"expected temporary choice "+fields[0]);
                            if(use!=true)Check(retry.Saved,"cancelled operation changed workbook");
                        }
                        retry.Save();
                    }finally{retry.Close(false);}
                    using(var zip=ZipFile.OpenRead(path))
                    using(var ss=zip.GetEntry("xl/sharedStrings.xml").Open()){
                        XNamespace ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                        var first=XDocument.Load(ss).Descendants(ns+"si").First();
                        if(fields[0]=="2" || fields[0]=="42")CheckMixedFonts(zip,first,ns,fields[0]);
                        Check(string.Concat(first.Descendants(ns+"t").Select(x=>x.Value))==value,"temporary font file text "+fields[0]);
                    }
                    dynamic second=app.Workbooks.Open(path,0,true);
                    try{
                        dynamic cell=second.Worksheets[1].Range["A1"];
                        string east=cell.Characters[1,1].Font.Name;
                        Check(cell.Value2==value && (east=="等线" || east=="DengXian"),"temporary font reopen "+fields[0]+" "+east);
                        if(fields[0]=="2") Check(cell.Characters[3,1].Font.Name==EN,"fallback English");
                        if(fields[0]=="18") Check(cell.Characters[3,1].Font.Name=="Calibri","unchanged English");
                    }finally{second.Close(false);}
                }
                Log("PASS "+fields[0]+" "+(skipped?"untouched + cancel + decline + approved substitution":"applied")+" | saved XML and reopened");
            }finally{File.Delete(path);}
        }
        Check(handled+protectedCells==38,"cases missing");
        Log("PASS Excel matrix applied="+handled+" protected="+protectedCells);
        dynamic wb=app.Workbooks.Add(-4167);
        string file=Path.Combine(root,Guid.NewGuid().ToString("N")+".xlsx");
        try{
            dynamic sh=wb.Worksheets[1];dynamic range=sh.Range["A1:A6"];range.Font.Name="Calibri";
            sh.Range["A1"].Value2="中文ABC中文";sh.Range["A1"].Characters[1,3].Font.Bold=true;sh.Range["A1"].Characters[4,3].Font.Italic=true;
            sh.Range["A2"].Value2=123;sh.Range["A3"].Formula="=\"中文ABC\"";sh.Range["A4"].Formula="=\"中文\"";sh.Range["A5"].Formula="=\"ABC\"";sh.Range["A6"].Value2="简体123 ABC中文!";
            range.Select();string message=Apply((object)app,"EXCEL");
            Check(message.Contains("公式") && message.Contains("A6"),"skip notes");
            sh.Range["C1:D2"].Merge();sh.Range["C1"].Value2="中文ABC";
            sh.Range["E5"].Value2="中文ABC";app.Union(sh.Range["C1:D2"],sh.Range["E5"]).Select();Apply((object)app,"EXCEL");
            sh.Range["H1"].Value2="中文ABC";sh.Range["H1"].Select();Apply((object)app,"EXCEL",CN,"");
            sh.Range["I1"].Value2="样品A质量";sh.Range["I1"].Select();Apply((object)app,"EXCEL","SimSun",EN);
            sh.Range["K1:K5001"].Select();ExpectBlock((object)app,"5,000");
            sh.Range["K1"].Value2=string.Concat(Enumerable.Repeat("中a",7501));sh.Range["K1"].Select();ExpectBlock((object)app,"分段");sh.Range["K1"].ClearContents();
            sh.Protect();ExpectBlock((object)app,"保护");sh.Unprotect();
            wb.SaveAs(file,51);
        }finally{wb.Close(false);}
        dynamic check=app.Workbooks.Open(file,0,true);
        try{
            dynamic s=check.Worksheets[1]; dynamic a=s.Range["A1"];
            Check(a.Value2=="中文ABC中文" && a.Characters[1,1].Font.Bold && a.Characters[4,1].Font.Italic && a.Characters[1,1].Font.Name==CN && a.Characters[3,1].Font.Name==EN,"styles");
            Check(s.Range["A2"].Value2==123 && s.Range["A2"].Font.Name==EN && s.Range["A3"].Formula=="=\"中文ABC\"" && s.Range["A3"].Font.Name=="Calibri" && s.Range["A4"].Font.Name==CN && s.Range["A5"].Font.Name==EN && s.Range["A6"].Value2=="简体123 ABC中文!" && s.Range["A6"].Font.Name=="Calibri","formulas");
            Check(s.Range["C1"].Characters[3,1].Font.Name==EN && s.Range["E5"].Characters[1,1].Font.Name==CN,"merged multi");
            Check(s.Range["H1"].Characters[1,1].Font.Name==CN && s.Range["H1"].Characters[3,1].Font.Name!=EN && s.Range["I1"].Value2=="样品A质量" && s.Range["I1"].Characters[3,1].Font.Name==EN,"Chinese only and supported mixed");
            Log("PASS Excel styles, formulas, numbers, simultaneous safe and skipped cells, merged areas, protection, limits, capture");
        }finally{check.Close(false);File.Delete(file);}
    }
    static void ExpectBlock(object app,string expected){
        try{Apply(app,"EXCEL");}catch(TargetInvocationException ex){if(ex.GetBaseException().Message.Contains(expected))return; throw;}
        throw new Exception("Expected "+expected);
    }
}
