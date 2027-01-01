using System;
using System.Xml;
using System.Reflection;
using System.Runtime.InteropServices;
using DissertationAuditor;
public class MockStory {
 public string Text {get;set;}
 public MockStory Content {get{return this;}}
 public int End {get{return Text.Length;}}
 public int Reads,LastPosition;
 public bool Shift;
 public MockRange Range(int start,int end){
  Reads++;LastPosition=start;
  return new MockRange{Text=Shift?"wrong":Text.Substring(start).Split('\r')[0]};
 }
 public MockRange Duplicate {get{return new MockRange{Owner=this};}}
}
public class MockRange {
 public string Text {get;set;}
 public MockStory Owner;
 public MockRange Find {get{return this;}}
 public void ClearFormatting(){}
 public bool Execute(string literal,bool a,bool b,bool c,bool d,bool e,bool forward,int wrap,bool format){
  foreach(string line in Owner.Text.Split('\r')){
   if(line.Contains(literal.Replace("^w"," "))){Text=line;return true;}
  }
  return false;
 }
 public void Expand(int unit){if(unit!=4)throw new Exception("Paragraph expected");}
 public void Collapse(int direction){Text=Owner.Text.Split('\r')[0];}
 public int Move(int unit,int offset){
  Owner.Reads++;
  Text=Owner.Text.Split('\r')[offset];
  return offset;
 }
}
class CheckBuild {
 static MockRange Find(Type type,MockStory story,int number,string preview,bool changed){
  var indexType=type.GetNestedType("StoryIndex",BindingFlags.NonPublic);
  var index=Activator.CreateInstance(indexType,new object[]{story.Text});
  var find=type.GetMethod("FindParagraph",BindingFlags.Static|BindingFlags.NonPublic);
  return (MockRange)find.Invoke(null,new object[]{story,number,preview,changed,index});
 }
 static void TestNavigation(Type type){
  string preview="A – проверяемая строка";
  var story=new MockStory{Text=new string('\r',850)+preview.Replace(" ","\u00a0")+"\r"};
  if(!Find(type,story,789,preview,true).Text.Contains("строка"))throw new Exception("Moved paragraph");
  string heading="Перечень сокращений и объяснений";
  story.Text=heading+"\t5"+new string('\r',83)+heading+"\r";
  foreach(bool changed in new bool[]{false,true}){
   if(Find(type,story,1,heading,changed).Text!=heading)throw new Exception("TOC selected instead of heading");
  }
  var body=new System.Text.StringBuilder();
  for(int i=1;i<=10000;i++)body.Append("Строка "+i+" "+new string('я',180)+"\r");
  story.Text=body.ToString();
  string late="Строка 9876 "+new string('я',180);
  foreach(bool shift in new bool[]{false,true}){
   story.Shift=shift;story.Reads=0;
   if(Find(type,story,9876,late.Substring(0,160)+"…",false).Text!=late || story.Reads>2)
    throw new Exception("Long document navigation");
  }
  story.Shift=false;
  story.Text="Ячейка\r\aЗначение поля\r";
  if(Find(type,story,2,"Значение поля",true).Text!="Значение поля")throw new Exception("Table marker");
  story.Text="Заголовок\r12. Достоверность измерений [15]\r";
  if(!Find(type,story,9,"Достоверность измерений [14]",true).Text.StartsWith("12."))throw new Exception("Native text fallback");
  story.Text="Первый раздел\rПовтор\rВторой раздел\rПовтор\rКонец";
  if(Find(type,story,1,"Повтор\0Второй раздел\0Конец",true).Text!="Повтор" || story.LastPosition!=story.Text.LastIndexOf("Повтор"))
   throw new Exception("Repeated paragraph context");
  story.Text=preview+"\r"+preview;
  try{
   Find(type,story,1,preview,true);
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
