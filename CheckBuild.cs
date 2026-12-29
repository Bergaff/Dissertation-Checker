using System;
using System.Xml;
using System.Reflection;
using System.Runtime.InteropServices;
using DissertationAuditor;
class CheckBuild {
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
   using(var window=(IDisposable)Activator.CreateInstance(t,BindingFlags.Instance|BindingFlags.NonPublic|BindingFlags.Public,null,new object[]{null},null)){}
   Console.WriteLine("COM interfaces, window and Ribbon XML: OK");
   return 0;
  }catch(Exception e){Console.Error.WriteLine(e);return 1;}
 }
}
