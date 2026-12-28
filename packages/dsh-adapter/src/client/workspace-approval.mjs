// Host-only instructions for the exact, same-turn sync recipe. Do not use
// the generative editor's budget or create a new generation window here.
export function directSync(command,plan,controller,kind) {
  if(command.workspaceEdit?.direct!==true)return false;
  const ops=command.ops;
  const linked=command.workspaceEdit.linked===true;
  // Only checked in-place text replacements may span several slides.
  const safePlan=!plan.danger || (linked && kind==='pptx' && plan.reasons?.length===1 && plan.reasons[0]==='wide');
  const valid=command.workspaceView && Number.isInteger(command.workspaceEdit.revision) &&
    !controller.state.generating?.stopped && !controller.state.unsaved && !controller.state.dirty && !controller.state.unstaged && safePlan &&
    Array.isArray(ops) && ops.length>0 && ops.length<=(linked?24:2) &&
    ops.every((op,i)=>typeof op.text==='string' && (kind==='pptx'?
      op.op==='setText' && op.shapeId!=null && op.slideId!=null :
      kind==='docx' && (linked ? op.op==='setText' && Number.isSafeInteger(op.paragraph) && op.paragraph>=0 : command.workspaceEdit.refresh ? op.op==='setText' && op.paragraph===i : i===0?op.op==='setText' && op.paragraph===0:op.op==='insertParagraph' && op.at==='end')));
  if(!valid)throw Error('SYNC_EDIT_NOT_SAFE');
  return true;
}
