"""SNB Activity review dialog presentation. Never stores approved ratings here.

Data from source workbooks is passed as JSON and rendered only via textContent;
no spreadsheet cell, customer text or model note is executed as HTML/JS.
"""
import streamlit as st


_REVIEW_CSS = """
.ejada-review{direction:rtl;font-family:Cairo,Tahoma,sans-serif;color:#f0fafc;background:#0e2a47;padding:14px;border-radius:14px}
.ejada-review *{box-sizing:border-box}
.ejada-review .header{display:flex;justify-content:space-between;gap:8px;align-items:center;margin-bottom:12px}
.ejada-review h3{font-size:18px;font-weight:800;margin:0}
.ejada-review .count{border-radius:14px;background:#173d5c;color:#b9f2d8;padding:5px 12px}
.ejada-review .tabs{display:flex;gap:8px;margin-bottom:12px}
.ejada-review button,.ejada-review select{font:700 13px Cairo,Tahoma,sans-serif;cursor:pointer}
.ejada-review .tabs button{border-radius:999px;border:1px solid #557083;background:#123852;color:#d4e5ed;padding:9px 18px}
.ejada-review .tabs button.active{background:linear-gradient(135deg,#2fb5a6,#5be39a);color:#0e2a47;border:0}
.ejada-review .toolbar{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:9px;flex-wrap:wrap}
.ejada-review .toolbar select,.ejada-review .row-select{background:#1d4765;border:1px solid #5b7285;border-radius:8px;padding:8px;color:#fff;max-width:100%}
.ejada-review .tablewrap{overflow:auto;max-height:min(60vh,650px);border:1px solid #35516a;border-radius:12px}
.ejada-review table{border-collapse:collapse;width:100%;min-width:790px;text-align:right}
.ejada-review th{position:sticky;top:0;z-index:2;background:#123b59;padding:10px;color:#ccf8e1;white-space:nowrap;font-size:12px}
.ejada-review td{padding:10px 12px;border-bottom:1px solid #31516b;font-size:12px;vertical-align:top}
.ejada-review tr:nth-child(even){background:#163652}
.ejada-review tr:nth-child(odd){background:#102c47}
.ejada-review .note{min-width:230px;max-width:400px;overflow-wrap:anywhere;white-space:normal;line-height:1.7}
.ejada-review .time{direction:ltr;unicode-bidi:isolate;white-space:nowrap}
.ejada-review .similarity{color:#5be39a;font-weight:800}
.ejada-review .low{background:#6d5b15;color:#ffdc70;padding:3px 7px;border-radius:6px}
.ejada-review .empty{border:1px dashed #55778b;padding:30px;text-align:center;border-radius:12px}
.ejada-review .footer{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-top:12px}
.ejada-review .approve{background:linear-gradient(135deg,#2fb5a6,#5be39a);color:#0e2a47;border:0;border-radius:9px;padding:11px 20px}
.ejada-review .muted{color:#bfd0d9;font-size:12px}
"""

_REVIEW_JS = r"""
export default function({parentElement,data,setStateValue,setTriggerValue}) {
  const root=parentElement.querySelector(".ejada-review");
  if(!root) return;
  const tabs=["new","slash"];
  const labels={new:"الإفادات الجديدة",slash:"محتاجة تتراجع"};
  const state=parentElement.__ejadaReviewUI||(parentElement.__ejadaReviewUI={
    tab:"new",sort:"default",edits:{new:{},slash:{}},seq:0,scope:""
  });
  if(state.scope!==data.scope){
    state.tab="new";state.sort="default";state.edits={new:{},slash:{}};
    state.scope=data.scope;
  }
  for(const tab of tabs) state.edits[tab]={...(data.drafts?.[tab]||{}),...state.edits[tab]};
  function el(tag,klass,text){
    const node=document.createElement(tag);
    if(klass)node.className=klass;
    if(text!==undefined)node.textContent=String(text??"");
    return node;
  }
  function render(){
    root.replaceChildren();
    const head=el("div","header");
    head.append(el("h3","", "محتاجة مراجعة"),
      el("span","count", ((data.rows?.new||[]).length+(data.rows?.slash||[]).length)+" صف / إفادة"));
    root.append(head);
    const tabbar=el("div","tabs");
    tabs.forEach(tab=>{
      const b=el("button",state.tab===tab?"active":"",labels[tab]+" ("+(data.rows?.[tab]||[]).length+")");
      b.type="button";b.onclick=()=>{state.tab=tab;state.sort="default";render();};
      tabbar.append(b);
    });
    root.append(tabbar);
    const toolbar=el("div","toolbar");
    toolbar.append(el("span","muted","كل الصفوف متاحة في الجدول القابل للتمرير"));
    const sort=el("select","");
    for(const [value,label] of [["default","الترتيب الأصلي"],["desc","التشابه: الأعلى للأقل"],["asc","التشابه: الأقل للأعلى"]]){
      const option=el("option","",label);option.value=value;sort.append(option);
    }
    sort.value=state.sort;
    sort.onchange=()=>{state.sort=sort.value;render();};
    toolbar.append(sort);root.append(toolbar);
    const rows=[...(data.rows?.[state.tab]||[])];
    if(state.sort!=="default")rows.sort((a,b)=>{
      const difference=(Number(a.score)||0)-(Number(b.score)||0);
      return (state.sort==="asc"?difference:-difference)||(a.original_order-b.original_order);
    });
    if(!rows.length){root.append(el("div","empty","لا توجد صفوف محتاجة مراجعة في النطاق الحالي"));}
    else {
      const wrap=el("div","tablewrap");
      const table=el("table","");
      const thead=el("thead",""),theadRow=el("tr","");
      const columns=state.tab==="new"
        ? [["note","الإفادة"],["count","عدد المكالمات"],["closest","أقرب إفادة في الموديل"],["score","نسبة التشابه"],["choice","تقييم الإفادة"]]
        : [["file_row","رقم الصف في الملف"],["collector","المحصل"],["note","الإفادة"],["reason","سبب المراجعة"],["time","وقت المكالمة"],["score","نسبة التشابه"],["choice","احسب المكالمة"]];
      columns.forEach(([,title])=>theadRow.append(el("th","",title)));
      thead.append(theadRow);table.append(thead);
      const tbody=el("tbody","");
      rows.forEach(row=>{
        const tr=el("tr","");
        columns.forEach(([field])=>{
          const td=el("td",field==="note"?"note":field==="time"?"time":"");
          if(field==="choice"){
            const sel=el("select","row-select");
            for(const name of ["اختاري التقييم","ناجحة","غير ناجحة"]){
              const option=el("option","",name);option.value=name;sel.append(option);
            }
            sel.value=state.edits[state.tab][row.id]||row.suggested||"اختاري التقييم";
            sel.onchange=()=>{
              state.edits[state.tab][row.id]=sel.value;
              state.seq+=1;
              setStateValue("change",{scope:data.scope,revision:data.revision,seq:state.seq,
                tab:state.tab,id:row.id,choice:sel.value});
            };
            td.append(sel);
          } else if(field==="score"){
            const score=Number(row.score)||0;
            const span=el("span",score<50?"low":"similarity",score.toFixed(2).replace(/\.00$/,"")+"%");
            td.append(span);
          } else td.textContent=String(row[field]??"");
          tr.append(td);
        });
        tbody.append(tr);
      });
      table.append(tbody);wrap.append(table);root.append(wrap);
    }
    const foot=el("div","footer");
    foot.append(el("span","muted","الاقتراحات والتعديلات غير معتمدة حتى الضغط على اعتماد"));
    const approve=el("button","approve",state.tab==="new"
      ?"اعتماد تقييم الإفادات المحددة"
      :"اعتماد تقييم الإفادات المحددة للمراجعة");
    approve.type="button";approve.disabled=!rows.length;
    approve.onclick=()=>{
      state.seq+=1;
      const choices={};
      rows.forEach(row=>{choices[row.id]=state.edits[state.tab][row.id]||row.suggested||"اختاري التقييم";});
      setTriggerValue("approve",{scope:data.scope,revision:data.revision,
        seq:state.seq,tab:state.tab,choices});
    };
    foot.append(approve);root.append(foot);
  }
  render();
}
"""


review_component = st.components.v2.component(
    name="ejada_activity_review_modal",
    html='<section class="ejada-review" dir="rtl"></section>',
    css=_REVIEW_CSS,
    js=_REVIEW_JS,
)


def show_review_table(rows, drafts, scope, revision):
    """Return untrusted UI events for validation by the report's existing handlers."""
    return review_component(
        key="ejada_activity_review_modal_component",
        data={"rows":rows, "drafts":drafts, "scope":scope, "revision":revision},
        default={"change":None},
        on_change_change=lambda:None,
        on_approve_change=lambda:None,
        height=590,
    )
