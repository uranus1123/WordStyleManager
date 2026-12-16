using System;
using System.Linq;
using System.Windows.Forms;
using System.Collections.Generic;
using StyleManager;

public class BlockedDocument {
    public bool ReadOnly {get{return false;}}
    public int ProtectionType {get{return -1;}}
    public bool EnforceStyle {get{return true;} set{}}
    public class Records:List<Record> {
        public Record this[string key]{get{throw new System.Runtime.InteropServices.COMException();}}
    }
    public Records Variables=new Records{new Record()};
    public class Record {
        public string Name="WSM_Locked";
        public string Value="v1:";
    }
}
class PanelTests {
    [STAThread] static void Main(){
        var rows=new List<Finding>{
            new Finding("A","Unused",CleanupAction.Delete),
            new Finding("B","Alias",CleanupAction.Repair),
            new Finding("C","Referenced",CleanupAction.Keep)
        };
        using(var dialog=new CleanupDialog(rows)){
            dialog.ShowInTaskbar=false;
            dialog.Opacity=0;
            dialog.Show();
            var buttons=dialog.Controls.OfType<FlowLayoutPanel>().Single().Controls.OfType<Button>().ToArray();
            var list=dialog.Controls.OfType<ListView>().Single();
            if(dialog.Selection.Count!=0||buttons[2].Enabled)throw new Exception("Default selection");
            buttons[0].PerformClick();
            if(dialog.Selection.Count!=2||!buttons[2].Enabled)throw new Exception("Select all");
            list.Items[2].Checked=true;
            if(list.Items[2].Checked)throw new Exception("Protected row");
            list.Items[0].Checked=false;
            if(dialog.Selection.Single().Name!="A")throw new Exception("Single selection");
            buttons[1].PerformClick();
            if(dialog.Selection.Count!=0||buttons[2].Enabled)throw new Exception("Clear selection");
            Console.WriteLine("PASS selection, select all, protected row and clear");
        }
        using(var panel=new ManagerPanel(null)){
            var d=new BlockedDocument();
            panel.Attach(d);
            try{panel.SetLock(false);}
            catch(Exception ex){
                if(!ex.Message.Contains("仍在强制")||d.Variables.Count!=1)throw;
                Console.WriteLine("PASS refused unlock reported and marker retained");
                return;
            }
            throw new Exception("Silent unlock failure");
        }
    }
}
