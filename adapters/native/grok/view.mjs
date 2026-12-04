import {rememberFileZoom,completed} from '../../../packages/workspace/native-header.mjs';
const query=new URLSearchParams(location.search),view=query.get('view'),origin=query.get('parentOrigin');
addEventListener('message',e=>{
  const m=e.data;
  if(e.source!==parent||e.origin!==origin||m?.type!=='office:workspace-view'||m.view!==view)return;
  if(m.theme)document.documentElement.dataset.officeTheme=m.theme;
  if(m.init)void rememberFileZoom(document,m.suite,Number(query.get('previousZoom')),value=>parent.postMessage({type:'office:zoom',view,value},origin));
  if(m.completed)void completed(document,m.suite);
});
