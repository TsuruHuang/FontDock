using System;
using System.Drawing;
using System.Collections;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using System.Xml.Linq;

internal static partial class Review
{
    const BindingFlags AllStatic = BindingFlags.NonPublic|BindingFlags.Public|BindingFlags.Static;
    const BindingFlags Instance = BindingFlags.NonPublic|BindingFlags.Public|BindingFlags.Instance;
    static object Store(string method,params object[] args){
        return T("FavoriteStore").GetMethod(method,AllStatic).Invoke(null,args);
    }
    static object Call(object obj,string method,params object[] args){
        return obj.GetType().GetMethod(method,Instance).Invoke(obj,args);
    }
    static object Field(object obj,string field){return obj.GetType().GetField(field,Instance).GetValue(obj);}
    static void Reject(Action action){
        try{action();}catch(TargetInvocationException e){if(e.GetBaseException().GetType()==T("FontDockException"))return;throw;}
        throw new Exception("Expected rejected change");
    }
    static object Pref(string c,string e){
        var setting=Create("PreferredFonts");
        T("PreferredFonts").GetProperty("Chinese").SetValue(setting,c,null);
        T("PreferredFonts").GetProperty("English").SetValue(setting,e,null);
        return setting;
    }
    static void Ui(){
        // Redirect only this test process's private static paths. Never permit writes to live settings.
        string root=Path.GetFullPath(Path.Combine("work",Guid.NewGuid().ToString("N")));
        string dir=Path.Combine(root,"Data");
        Directory.CreateDirectory(dir);
        string fav=Path.Combine(dir,"favorites.json"),pref=Path.Combine(dir,"preferences.json");
        foreach(string key in new[]{"DirectoryPath","FavoritesPath","PreferencesPath"}){
            var field=T("FavoriteStore").GetField(key,AllStatic);
            field.SetValue(null,key=="DirectoryPath"?dir:key=="FavoritesPath"?fav:pref);
            Check(((string)field.GetValue(null)).StartsWith(dir+Path.DirectorySeparatorChar) || field.GetValue(null).Equals(dir),"test isolation");
        }
        string backup=Path.Combine(root,"backup.json");
        var connect=Create("Connect");
        foreach(string id in new[]{"Microsoft.Word.Document","Microsoft.PowerPoint.Presentation","Microsoft.Excel.Workbook"}){
            var xml=XElement.Parse((string)Call(connect,"GetCustomUI",id));
            Check(xml.Descendants().Count(x=>(string)x.Attribute("id")=="FontDockGitHub" &&
                (string)x.Attribute("onAction")=="OpenGitHub")==1,"GitHub menu in "+id);
            foreach(var attr in xml.DescendantsAndSelf().Attributes().Where(x=>new[]{"getSupertip","onLoad","getContent","onAction"}.Contains(x.Name.LocalName)))
                Check(T("IRibbonCallbacks").GetMethod(attr.Value)!=null,"missing "+attr.Value);
        }
        var original=Store("ReadPreferences");
        Store("SavePreferences",original,Pref("宋体",EN));
        Store("SavePreferences",original,Pref("等线","Arial"));
        Check(File.ReadAllText(pref).Contains("宋体") && File.ReadAllText(pref).Contains("Arial"),"preference merge");
        Reject(()=>Store("SavePreferences",original,Pref("黑体",EN)));
        Check(((string)Call(connect,"GetPreferredTip",(object)null)).Contains("Arial"),"tooltip");
        using(var settings=(Form)Create("PreferencesForm")){
            var layout=(TableLayoutPanel)settings.Controls[0];
            var preview=layout.GetControlFromPosition(0,2);
            var picker=(ComboBox)Field(settings,"chinese");
            picker.Text="";Check(preview.Text.Contains("沿用"),"blank preview");
            picker.Text="NotInstalledXYZ";Check(preview.Text.Contains("未找到"),"missing preview");
            picker.Text=CN;Check(preview.Font.Name==CN,"preference preview");
        }
        using(var x=(Form)Create("FavoritesForm"))
        using(var y=(Form)Create("FavoritesForm")){
            var l=(ListBox)Field(x,"list");var c=(ComboBox)Field(x,"chinese");var e=(ComboBox)Field(x,"english");
            var n=(TextBox)Field(x,"name");
            Check(l.Items.Count==6 && c.Text=="等线","defaults");
            n.Text="正文 & 样例";e.Text=EN;Call(x,"SaveFavorite");
            Reject(()=>Call(y,"SaveFavorite"));Reject(()=>Call(y,"RemoveFavorite"));
            c.Text="黑体";n.Text="论文正文";Call(x,"MoveOne",1);
            Check(c.Text=="黑体" && n.Text=="论文正文" && l.SelectedIndex==1,"retain draft");
            Call(x,"SaveFavorite");
            string current=File.ReadAllText(fav);
            Check(current.Contains("论文正文"),"display name");
            var menu=XElement.Parse((string)Call(connect,"GetFavorites",(object)null));
            Check(menu.Elements().Count()==6 && menu.Elements().All(item=>item.Attribute("getImage")!=null),"gallery");
            var render=T("Connect+Picture").GetMethod("Render",AllStatic);
            foreach(var f in (IList)Store("Read"))Check(render.Invoke(null,new[]{f,Field(x,"catalog")})!=null,"glyph");
            Store("Export",backup);
            string prefs=File.ReadAllText(pref);
            Call(x,"RemoveFavorite");Check(((IList)Store("Read")).Count==5,"remove");
            Store("Recover",false,true,false);Check(File.ReadAllText(fav)==current,"manual undo");
            File.WriteAllText(fav,"[");Reject(()=>Store("Read"));
            Store("Recover",false,true,true);Check(((IList)Store("Read")).Count==5,"recovery");
            File.WriteAllText(pref,"{");Reject(()=>Store("ReadPreferences"));
            Store("Recover",true,true,true);
            Check(Directory.GetFiles(dir,"*.damaged-*").Length==2,"preserved malformed");
            Store("Import",Store("LoadBackup",backup));
            Check(File.ReadAllText(fav)==current && File.ReadAllText(pref)==prefs,"import roundtrip");
            File.WriteAllText(backup,"{}");Reject(()=>Store("LoadBackup",backup));
            Check(File.ReadAllText(fav)==current && File.ReadAllText(pref)==prefs,"invalid import unchanged");
        }
        using(var capture=(Form)Activator.CreateInstance(T("FavoritesForm"),new[]{Preferred(CN,EN)})){
            Check(((ComboBox)Field(capture,"chinese")).Text==CN && ((ComboBox)Field(capture,"english")).Text==EN,"capture editor");
            Call(capture,"SaveFavorite"); Check(((IList)Store("Read")).Count==7,"capture save");
        }
        File.Delete(fav+".bak");Store("SeedBackups");Check(File.Exists(fav+".bak"),"upgrade seed");
        foreach(string f in Directory.GetFiles(dir)) File.Delete(f);
        File.Delete(backup);Directory.Delete(dir);Directory.Delete(root);
        Log("PASS isolated UI: drafts, conflict protection, aliases, preview, images, capture, import/export, recovery and damaged originals");
    }
}
