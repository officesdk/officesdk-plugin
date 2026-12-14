import test from 'node:test';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {fileURLToPath} from 'node:url';
import {prepareOfficeFile,dispatch} from '../../../adapters/native/minimax/mcp/prepare-file.mjs';
import {resolve} from 'node:path';

const repo=resolve(fileURLToPath(new URL('../../../',import.meta.url)));

test('MiniMax recognizes indirect training and inventory prompts but respects chat-only requests',()=>{
  const hook=(prompt)=>execFileSync(process.execPath,[resolve(repo,'adapters/native/minimax/hooks/office-intent.cjs')],{input:JSON.stringify({prompt}),encoding:'utf8'}).trim();
  for (const prompt of ['给新志愿者准备一份投屏逐页讲的培训材料','准备简短的投屏逐页培训稿','做份物料台账，结余自动算','做库存台账']) {
    assert.match(JSON.parse(hook(prompt)).hookSpecificOutput.additionalContext,/skipped.*未回答/);
  }
  for (const prompt of ['投屏连接不上怎么办','只在聊天里给出物资台账','准备投屏培训稿，不要生成文件','用 WPS 打开文档，不用 OfficeSDK']) assert.equal(hook(prompt),'');
});

test('MiniMax ignores recommended counts if the questionnaire was skipped or cancelled',()=>{
  for (const chatAnswers of [{skipped:true,slideCount:3},{cancelled:true},{skipped:true}]) {
    const result=prepareOfficeFile({file:resolve(repo,'review.pptx'),action:'create',chatAnswers},repo);
    assert.equal(result.cancelled,true);
    assert.equal(result.arguments,undefined);
  }
});

test('MiniMax requires a count, ignores stale style suggestions and keeps templates opt-in', async()=>{
  const file=resolve(repo,'review.pptx'), args={file,action:'create'};
  assert.equal(prepareOfficeFile(args,repo).needsUserConfirmation,true);
  assert.equal(prepareOfficeFile(args,repo).styles,undefined);
  assert.deepEqual(prepareOfficeFile(args,repo).questions.map(q=>q.id),['slideCount']);
  const chatAnswers={slideCount:6,style:'slide-002'};
  const plan=(options)=>prepareOfficeFile({...args,...options},repo).arguments.path;
  assert.match(plan({chatAnswers}),/style=content/);
  assert.match(plan({chatAnswers:{slideCount:6}}),/count=6/);
  assert.match(plan({chatAnswers,designMode:'template'}),/style=slide-002/);
  assert.throws(()=>plan({designMode:'template',chatAnswers:{slideCount:6}}));
  assert.throws(()=>plan({chatAnswers:{slideCount:0}}));
  const reply=await dispatch({jsonrpc:'2.0',id:1,method:'tools/list'});
  assert.ok(reply.result.tools.some(t=>t.name==='selection_rewrite'));
});

test('Hermes and personal imports confirm only the requested questions, including cancellation',()=>{
  execFileSync(process.platform==='win32'?'python':'python3',['-IB','-c',`
import runpy
for root in ['adapters/native/hermes','catalog/hermes']:
    module=runpy.run_path(root+'/native_questions.py')
    for mode in ['content','template']:
        args=dict(path='sample.pptx',pages=[dict(slideCount=6)],styles=[dict(style='slide-002')],designMode=mode)
        questions,pages,styles=module['form'](args)
        assert len(questions)==(2 if mode=='template' else 1)
        entry=dict(questions=questions,pages=pages,styles=styles)
        rows=[dict(status='answered',question=q['question'],choices_offered=q['choices'],user_response=q['choices'][0]) for q in questions]
        assert module['selected'](entry,dict(outcome='cancelled',responses=rows)) is None
        assert module['selected'](entry,dict(outcome='submitted',responses=rows[:-1])) is None
        answers=module['selected'](entry,dict(outcome='submitted',responses=rows))
        assert answers==({'slideCount':'6','style':'slide-002'} if mode=='template' else {'slideCount':'6'})
`],{cwd:repo});
});
