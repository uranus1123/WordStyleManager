using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace StyleManager {
public enum CleanupAction { Keep, Delete, Repair }
public sealed class Finding {
    public readonly string Name,Reason;
    public readonly CleanupAction Action;
    public Finding(string name,string reason,CleanupAction action){
        Name=name;Reason=reason;Action=action;
    }
}
internal sealed class CleanupDialog:Form {
    readonly ListView items=new ListView{Dock=DockStyle.Fill,View=View.Details,CheckBoxes=true,
        FullRowSelect=true,HideSelection=false,ShowItemToolTips=true};
    readonly Label status=new Label{Dock=DockStyle.Top,AutoSize=false};
    readonly Button apply=new Button{Text="处理所选",AutoSize=true,DialogResult=DialogResult.OK};
    bool changing;
    public List<Finding> Selection {
        get{return items.CheckedItems.Cast<ListViewItem>().Select(i=>(Finding)i.Tag)
            .Where(f=>f.Action!=CleanupAction.Keep).ToList();}
    }
    public CleanupDialog(List<Finding> findings){
        Text="检查清理 · "+findings.Count+" 项";
        Font=new Font("Microsoft YaHei UI",10);
        int u=Font.Height;
        StartPosition=FormStartPosition.CenterScreen;
        ClientSize=new Size(36*u,23*u);
        MinimumSize=new Size(25*u,16*u);
        Padding=new Padding(u/2);
        status.Height=u*4;
        var bar=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=3*u,WrapContents=false};
        var all=new Button{Text="全选可处理项",AutoSize=true};
        var clear=new Button{Text="清空选择",AutoSize=true};
        var cancel=new Button{Text="取消",AutoSize=true,DialogResult=DialogResult.Cancel};
        CancelButton=cancel;
        bar.Controls.AddRange(new Control[]{all,clear,apply,cancel});
        Controls.AddRange(new Control[]{items,status,bar});
        items.Columns.Add("样式名称",14*u);
        items.Columns.Add("处理",4*u);
        items.Columns.Add("检查结果",15*u);
        foreach(var f in findings.OrderByDescending(x=>x.Action).ThenBy(x=>x.Name)){
            var row=new ListViewItem(new[]{f.Name,f.Action==CleanupAction.Delete?"删除":
                f.Action==CleanupAction.Repair?"修复":"保留",f.Reason}){Tag=f,ToolTipText=f.Name+" · "+f.Reason};
            if(f.Action==CleanupAction.Keep)row.ForeColor=SystemColors.GrayText;
            items.Items.Add(row);
        }
        items.ItemCheck+=(s,e)=>{
            if(((Finding)items.Items[e.Index].Tag).Action==CleanupAction.Keep)e.NewValue=CheckState.Unchecked;
        };
        items.ItemChecked+=(s,e)=>{if(!changing)UpdateStatus();};
        all.Click+=(s,e)=>SelectBatch(true);
        clear.Click+=(s,e)=>SelectBatch(false);
        UpdateStatus();
    }
    void SelectBatch(bool value){
        changing=true;
        foreach(ListViewItem row in items.Items)row.Checked=value&&((Finding)row.Tag).Action!=CleanupAction.Keep;
        changing=false;UpdateStatus();
    }
    void UpdateStatus(){
        var selected=Selection;
        int repairs=selected.Count(f=>f.Action==CleanupAction.Repair);
        apply.Enabled=selected.Count>0;
        apply.Text=repairs>0?"生成修复结果":"删除所选";
        status.Text="已选 "+selected.Count+" 项    删除 "+(selected.Count-repairs)+"    修复 "+repairs+
            "\n"+(repairs>0?"所有勾选项写入同一份修复文件。当前文档保持不变。":
            "勾选后一次处理。仅删除时直接修改当前文档，不备份。")+"\n灰色项无法安全处理，已保留。";
    }
}
}
