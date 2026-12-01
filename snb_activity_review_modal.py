"""SNB Activity review dialog presentation. Never stores approved ratings here.

Data from source workbooks is passed as JSON and rendered only via textContent;
no spreadsheet cell, customer text or model note is executed as HTML/JS.
"""
import streamlit as st


_REVIEW_CSS = """
.ejada-review{direction:rtl;font-family:Cairo,Tahoma,sans-serif;color:#fff;background:transparent;padding:0 4px 4px;border-radius:0}
.ejada-review *{box-sizing:border-box}
.ejada-review .header{display:flex;justify-content:space-between;gap:8px;align-items:center;margin-bottom:12px}
.ejada-review h3{font-size:16.5px;font-weight:800;margin:0;color:#fff}
.ejada-review .count{font-size:11px;font-weight:800;border-radius:999px;padding:3.5px 12px;background:rgba(91,227,154,.13);border:1px solid rgba(91,227,154,.4);color:#5be39a}
.ejada-review .tabs{display:flex;gap:8px;margin-bottom:12px;align-items:center}
.ejada-review .tabs select{margin-inline-start:auto}
.ejada-review button,.ejada-review select{font:700 12px Cairo,Tahoma,sans-serif;cursor:pointer}
.ejada-review .tabs button{border-radius:999px;padding:8px 18px;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.12);color:rgba(255,255,255,.6)}
.ejada-review .tabs button.active{background:linear-gradient(135deg,#2fb5a6,#5be39a);color:#0E2A47;border:0;font-weight:800;box-shadow:0 3px 10px rgba(47,181,166,.35)}
.ejada-review .toolbar{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:9px;flex-wrap:wrap}
.ejada-review .tabs select,.ejada-review .toolbar select,.ejada-review .row-select{background:rgba(255,255,255,.07);border:1px solid rgba(127,214,224,.35);border-radius:10px;padding:7px 8px;color:#fff;max-width:100%}
.ejada-review .row-select option,.ejada-review .toolbar select option{background:#0E2A47;color:#fff}
.ejada-review .tablewrap{overflow:auto;max-height:min(60vh,650px);border:1px solid rgba(255,255,255,.08);border-radius:14px}
.ejada-review table{border-collapse:separate;border-spacing:0;width:100%;min-width:790px;text-align:right}
.ejada-review th{position:sticky;top:0;z-index:2;background:#0b1f31;color:rgba(255,255,255,.55);padding:10px 12px;white-space:nowrap;font-size:10.5px;font-weight:700;border-bottom:1px solid rgba(127,214,224,.28)}
.ejada-review td{padding:9px 12px;border-bottom:1px solid rgba(255,255,255,.05);font-size:12px;vertical-align:top;color:rgba(255,255,255,.88)}
.ejada-review tr:nth-child(even){background:rgba(255,255,255,.03)}
.ejada-review tr:nth-child(odd){background:transparent}
.ejada-review tbody tr:hover{background:rgba(91,227,154,.06)}
.ejada-review td{padding:4px 12px;vertical-align:middle}
.ejada-review .row-select{height:30px;min-height:0;padding:2px 8px;font-size:12px;line-height:1.2}
.ejada-review th{text-align:center}
.ejada-review th:not(:last-child),.ejada-review td:not(:last-child){border-left:1px solid rgba(127,214,224,.16)}
.ejada-review select option{background:#0E2A47;color:#fff}
.ejada-review .row-select option[value="اختاري التقييم"]{display:none}
.ejada-review .note{min-width:230px;max-width:400px;overflow-wrap:anywhere;white-space:normal;line-height:1.7}
.ejada-review .time{direction:ltr;unicode-bidi:isolate;white-space:nowrap}
.ejada-review .similarity{color:#5be39a;font-weight:800}
.ejada-review .low{background:rgba(127,214,224,.1);color:#7fd6e0;border:1px solid rgba(127,214,224,.32);padding:3px 8px;border-radius:999px}
.ejada-review .empty{border:1px dashed rgba(255,255,255,.25);padding:30px;text-align:center;border-radius:14px;color:rgba(255,255,255,.7)}
.ejada-review .footer{display:flex;align-items:center;justify-content:flex-end;gap:10px;margin-top:12px}
.ejada-review .approve{background:linear-gradient(135deg,#2fb5a6,#5be39a);color:#0E2A47;border:0;border-radius:999px;padding:10px 22px;font-weight:800;box-shadow:0 6px 16px rgba(47,181,166,.4)}
.ejada-review .muted{color:rgba(255,255,255,.65);font-size:11px}
.ejada-review tr.cur{background:rgba(91,227,154,.09);outline:1.5px solid rgba(91,227,154,.4);outline-offset:-1.5px}
"""

_REVIEW_JS = r"""
export default function({parentElement,data,setStateValue,setTriggerValue}) {
  const root=parentElement.querySelector(".ejada-review");
  if(!root) return;
  const tabs=["new","slash"];
  const labels={new:"الإفادات الجديدة",slash:"محتاجة تتراجع"};
  const state=parentElement.__ejadaReviewUI||(parentElement.__ejadaReviewUI={
    tab:"new",sort:"default",edits:{new:{},slash:{}},seq:0,scope:"",cursor:null,restoreFocus:null
  });
  if(state.scope!==data.scope){
    state.tab="new";state.sort="default";state.edits={new:{},slash:{}};
    state.scope=data.scope;state.cursor=null;state.restoreFocus=null;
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
    head.append(el("span","count", ((data.rows?.new||[]).length+(data.rows?.slash||[]).length)+" صف / إفادة"));
    root.append(head);
    const tabbar=el("div","tabs");
    tabs.forEach(tab=>{
      const b=el("button",state.tab===tab?"active":"",labels[tab]+" ("+(data.rows?.[tab]||[]).length+")");
      b.type="button";b.onclick=()=>{state.tab=tab;state.sort="default";state.cursor=null;render();};
      tabbar.append(b);
    });
    const sort=el("select","");
    for(const [value,label] of [["default","الترتيب الأصلي"],["desc","التشابه: الأعلى للأقل"],["asc","التشابه: الأقل للأعلى"]]){
      const option=el("option","",label);option.value=value;sort.append(option);
    }
    sort.value=state.sort;
    sort.onchange=()=>{state.sort=sort.value;render();};
    tabbar.append(sort);
    root.append(tabbar);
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
        tr.dataset.rowId=String(row.id);
        let rowSel=null;
        columns.forEach(([field])=>{
          const td=el("td",field==="note"?"note":field==="time"?"time":"");
          if(field==="choice"){
            const sel=el("select","row-select");
            for(const name of ["اختاري التقييم","ناجحة","غير ناجحة"]){
              const option=el("option","",name);option.value=name;sel.append(option);
            }
            sel.value=state.edits[state.tab][row.id]||row.suggested||"اختاري التقييم";
            sel.dataset.rowId=String(row.id);
            sel.onfocus=()=>{state.cursor=String(row.id);paint();};
            sel.addEventListener("keydown",(e)=>{
              if(e.key!=="ArrowDown"&&e.key!=="ArrowUp")return;
              e.preventDefault();
              const all=[...table.querySelectorAll(".row-select")];
              const i=all.indexOf(sel);
              const t=all[i+(e.key==="ArrowDown"?1:-1)];
              if(t){t.focus({preventScroll:true});t.scrollIntoView({block:"nearest"});}
            });
            sel.onchange=()=>{
              state.cursor=String(row.id);
              state.edits[state.tab][row.id]=sel.value;
              state.seq+=1;
              state.restoreFocus=String(row.id);
              setStateValue("change",{scope:data.scope,revision:data.revision,seq:state.seq,
                tab:state.tab,id:row.id,choice:sel.value});
            };
            rowSel=sel;
            td.append(sel);
          } else if(field==="score"){
            const score=Number(row.score)||0;
            const span=el("span",score<50?"low":"similarity",score.toFixed(2).replace(/\.00$/,"")+"%");
            td.append(span);
          } else td.textContent=String(row[field]??"");
          tr.append(td);
        });
        tbody.append(tr);
        tr.onclick=(e)=>{if(rowSel&&e.target!==rowSel){rowSel.focus({preventScroll:true});}};
      });
      table.append(tbody);wrap.append(table);root.append(wrap);
      function paint(){tbody.querySelectorAll("tr").forEach(t2=>t2.classList.toggle("cur",t2.dataset.rowId===state.cursor));}
      paint();
      wrap.tabIndex=0;
      wrap.addEventListener("focusin",(e)=>{
        if(e.target&&e.target.classList&&e.target.classList.contains("row-select"))return;
        if(state.cursor==null){const f=wrap.querySelector(".row-select");if(f){state.cursor=f.dataset.rowId;paint();}}
      });
    }
    if(rows.length){
    const foot=el("div","footer");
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
    if(state.restoreFocus){
      const target=[...root.querySelectorAll(".row-select")].find(s2=>s2.dataset.rowId===state.restoreFocus);
      state.restoreFocus=null;
      if(target){target.focus({preventScroll:true});target.scrollIntoView({block:"nearest"});}
    }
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
