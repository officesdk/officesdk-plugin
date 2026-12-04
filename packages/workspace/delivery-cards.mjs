import {paintPreview} from './delivery-preview.mjs';
import {showDeliveryStrips} from './delivery-strips.mjs';
import {deliverySurface,deliveryTokens} from './delivery-theme.mjs';


export function renderCards({files,tool,open,focusWorkspace,resize,report,reservedSpace,container,inlinePreview=true}) {
if(!document.getElementById('officesdk-expanded-card-style')){
const style=document.createElement('style');
style.id='officesdk-expanded-card-style';
style.textContent=`
[data-office-delivery]{${deliveryTokens}}
[data-office-delivery], [data-office-delivery] *{box-sizing:border-box}[data-office-delivery]{font:14px system-ui}[data-office-delivery]{padding:4px!important;max-width:408px}
[data-office-delivery]:has(>.office-delivery-card){padding:6px 5px 9px!important}
.office-delivery-card{position:relative;aspect-ratio:16/9;overflow:hidden;border-radius:13px;container-type:inline-size;background:var(--office-card-canvas);border:1px solid var(--office-card-border);box-shadow:var(--office-card-shadow)}
.office-delivery-card .office-card-bar{position:absolute;inset:auto 7px 7px}
.office-delivery-card .office-preview{display:block;width:100%;height:100%;background:white;color:#24292f;text-align:left;padding:0;border:0;overflow:hidden;cursor:pointer}
.office-paper{height:100%;overflow:hidden;pointer-events:none}.office-paper canvas{width:100%;display:block}.office-paper .slides{height:100%;object-fit:cover}
.office-paper table{width:100%;border-collapse:collapse;table-layout:fixed;font:clamp(10px,3cqw,14px)/1.35 system-ui}.office-paper :is(td,th){height:21px;padding:0 4px;border:1px solid #cdd3da;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.office-paper th{background:#eff1f3;font-weight:500;text-align:center}.office-paper thead th:first-child{width:8%}
.office-paper p,.office-paper strong{display:block;margin:10px 24px;font-size:12px}.office-paper strong{margin-top:18px;font-size:15px}
.office-delivery-card>.office-card-focus{${deliverySurface};position:absolute;top:8px;right:8px;border-radius:7px;height:29px;display:flex;align-items:center;gap:0;padding:6px;cursor:pointer;font:12px system-ui}
.office-delivery-card>.office-card-focus svg{width:16px;height:16px;flex:none;fill:none;stroke:currentColor;stroke-width:1.6;stroke-linecap:round;stroke-linejoin:round}.focus-label{max-width:0;overflow:hidden;white-space:nowrap;transition:max-width .15s}.office-card-focus:is(:hover,:focus-visible) .focus-label{max-width:70px;margin-left:4px}
#delivery-notice{margin:0;color:var(--office-card-text)}`;
document.head.append(style);
}
function fullCard({file,row,focus,primary}){
  const card=document.createElement('article'),preview=document.createElement('button'),paper=document.createElement('div');
  card.className='office-delivery-card office-delivery-motion';card.dataset.officeCardActions='';
  row.className='office-card-bar';preview.className='office-preview';preview.type='button';preview.setAttribute('aria-label',primary.getAttribute('aria-label'));
  paper.className='office-paper';preview.append(paper);preview.onclick=()=>primary.click();
  card.append(preview,row);
  if(focus){
    const hint=document.createElement('span');hint.className='focus-label';hint.textContent=focus.title;
    focus.append(hint);card.append(focus);
  }
  const compact=()=>{
    row.className='office-card-bar office-delivery-strip office-delivery-motion';
    if(focus?.parentNode===card){focus.querySelector('.focus-label')?.remove();row.insertBefore(focus,row.lastChild)}
    card.replaceWith(row);
  };
  tool('office_delivery_preview',{path:file.path}).then(r=>paintPreview(paper,r._meta.preview)).catch(()=>{
    if(!reservedSpace){compact();return}
    const hint=document.createElement('p');hint.textContent=document.documentElement.lang.startsWith('zh')?'缩略图暂不可用':'Preview unavailable';
    paper.replaceChildren(hint);
  });
  return card;
}
  return showDeliveryStrips(files,{container,keepCard:true,reservedSpace,focusWorkspace,decorate:inlinePreview ? fullCard : undefined,open,
    reveal:file=>tool('office_delivery_reveal',{path:file.path}),resize,report});
}
