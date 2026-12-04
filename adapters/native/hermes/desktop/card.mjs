import {renderCards} from '../../../../packages/workspace/delivery-cards.mjs';

export function fileCard({React,ctx,id,session,disabled,name,allowFocus,open}) {
  const root=React.useRef(null), actions=React.useRef(null);
  actions.current={open,ctx};
  React.useEffect(()=>{
    const node=root.current;
    if(!node || !name)return;
    const reply=node.closest('[data-message-id], [data-message-index], [data-role="assistant"], article') || node.parentElement;
    let count=-1;
    function render(){
      const next=reply.querySelectorAll('[data-office-delivered]').length;
      if(count===next)return;
      count=next;node.replaceChildren();
      const notice=document.createElement('div');notice.setAttribute('role','status');
      renderCards({files:[{name,path:id}],container:node,inlinePreview:next===1,
        open:()=>actions.current.open(false),
        focusWorkspace:allowFocus && !disabled ? ()=>actions.current.open(true) : undefined,
        report:error=>{notice.textContent=error.message},
        async tool(toolName){
          const route=toolName==='office_delivery_preview'?'/card-thumbnail':'/card-reveal';
          const result=await actions.current.ctx.rest(route,{method:'POST',body:{id,session}});
          return {_meta:result};
        }});
      node.append(notice);
    }
    const observer=new MutationObserver(render);observer.observe(reply,{subtree:true,childList:true});render();
    return ()=>{observer.disconnect();node.replaceChildren()};
  },[id,session,name,allowFocus,disabled]);
  return React.createElement('div',{ref:root,'data-office-delivered':id,inert:disabled||undefined});
}
