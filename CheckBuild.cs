using System;
using System.Xml;
using System.Reflection;
using System.Runtime.InteropServices;
using DissertationAuditor;
public class MockStory {
 public string Text {get;set;}
 public MockStory Content {get{return this;}}
 public MockStory Paragraphs {get{return this;}}
 public MockStory Range {get{return this;}}
 public int Count {get{return Text.Split('\r').Length;}}
 public MockStory this[int i] {get{return new MockStory{Text=Text.Split('\r')[i-1]};}}
}
class CheckBuild {
 static void TestNavigation(Type type){
  var find=type.GetMethod("FindParagraph",BindingFlags.Static|BindingFlags.NonPublic);
  string preview="A – проверяемая строка";
  var story=new MockStory{Text=new string('\r',850)+preview.Replace(" ","\u00a0")+"\r"};
  var result=(MockStory)find.Invoke(null,new object[]{story,789,preview,true});
  if(!result.Text.Contains("строка"))throw new Exception("Moved paragraph");
  string heading="Перечень сокращений и объяснений";
  story.Text=heading+"\t5"+new string('\r',83)+heading+"\r";
  foreach(bool changed in new bool[]{false,true}){
   var selected=(MockStory)find.Invoke(null,new object[]{story,1,heading,changed});
   if(selected.Text!=heading)throw new Exception("TOC selected instead of heading");
  }
  story.Text=preview+"\r"+preview;
  try{
   find.Invoke(null,new object[]{story,1,preview,true});
   throw new Exception("Ambiguous paragraph");
  }catch(TargetInvocationException ex){
   if(!ex.InnerException.Message.Contains("Несколько совпадений"))throw;
  }
 }
 [STAThread] static int Main(){
  try{
   var addin=new Connect();
   XmlDocument ribbon=new XmlDocument();
   ribbon.LoadXml(addin.GetCustomUI("Microsoft.Word.Document"));
   foreach(XmlElement button in ribbon.GetElementsByTagName("button")){
    if(typeof(ICommands).GetMethod(button.GetAttribute("onAction"))==null)throw new Exception("Ribbon callback");
   }
   foreach(Type type in new Type[]{typeof(IDTExtensibility2),typeof(IRibbonExtensibility),typeof(ICommands)}){
    var ptr=Marshal.GetComInterfaceForObject(addin,type);
    Marshal.Release(ptr);
   }
   var t=typeof(Connect).Assembly.GetType("DissertationAuditor.AuditWindow",true);
   TestNavigation(t);
   using(var window=(IDisposable)Activator.CreateInstance(t,BindingFlags.Instance|BindingFlags.NonPublic|BindingFlags.Public,null,new object[]{null},null)){}
   Console.WriteLine("COM interfaces, window and Ribbon XML: OK");
   return 0;
  }catch(Exception e){Console.Error.WriteLine(e);return 1;}
 }
}
