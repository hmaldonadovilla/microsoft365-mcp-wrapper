import test from 'node:test';
import assert from 'node:assert/strict';
import { TokenSession, textResult, resultValue } from './session-core.mjs';
const account='person@example.test';
const tokenA='first-test-token-'.repeat(4);
const tokenB='second-test-token-'.repeat(4);
const renewalUrl='http://127.0.0.1/test';
function fixture(overrides={}) {
  const workers=[];
  const session=new TokenSession({account,tools:['get-current-user','list-mail-messages'],renewalUrl,getExpiry:()=>null,createWorker:async token=>{
    const worker={token,closed:false,reply:textResult({value:[{id:token}]}),async call(name){return name==='get-current-user' ? textResult({userPrincipalName:account}) : this.reply;},async close(){this.closed=true;}};
    workers.push(worker);
    return worker;
  },...overrides});
  return {session,workers};
}
test('catalog-facing reads return a renewal URL before a token is supplied',async()=>{
  const {session}=fixture();
  assert.equal(session.status().connected,false);
  const result=await session.call('list-mail-messages');
  assert.equal(result.isError,true);
  assert.equal(resultValue(result).error,'TOKEN_REQUIRED');
  assert.equal(resultValue(result).renewalUrl,renewalUrl);
  assert.equal(resultValue(await session.call('send-mail')).error,'TOOL_NOT_ALLOWED');
});
test('a supplied token stays usable across repeated reads and is replaced atomically',async()=>{
  const {session,workers}=fixture();
  try {
    await session.activate('Bearer '+tokenA);
    assert.equal(workers[0].token,tokenA);
    for(let i=0;i<3;i++) assert.equal(resultValue(await session.call('list-mail-messages')).value[0].id,tokenA);
    assert.equal(workers[0].closed,false);
    await session.activate(tokenB);
    assert.equal(workers[0].closed,true);
    assert.equal(resultValue(await session.call('list-mail-messages')).value[0].id,tokenB);
  } finally {await session.close();}
  assert.equal(workers[1].closed,true);
});
test('a token for another account is rejected without losing the current session',async()=>{
  const {session,workers}=fixture();
  await session.activate(tokenA);
  const realFactory=session.createWorker;
  session.createWorker=async token=>{
    const worker=await realFactory(token);
    worker.call=async()=>textResult({userPrincipalName:'other@example.test'});
    return worker;
  };
  await assert.rejects(session.activate(tokenB),/different account/);
  assert.equal(workers[1].closed,true);
  assert.equal(workers[0].closed,false);
  assert.equal(session.status().connected,true);
  await session.close();
});
test('expiry closes the worker and subsequent reads request a fresh token',async()=>{
  let now=1000;
  const {session,workers}=fixture({now:()=>now,getExpiry:()=>2000});
  await session.activate(tokenA);
  now=2001;
  assert.equal(session.status().connected,false);
  assert.equal(resultValue(await session.call('list-mail-messages')).error,'TOKEN_EXPIRED');
  assert.equal(workers[0].closed,true);
  await session.close();
});
test('Graph permission errors keep the session, while invalid-token responses clear it',async()=>{
  const {session,workers}=fixture();
  await session.activate(tokenA);
  workers[0].reply=textResult({error:{code:'ErrorAccessDenied',message:'403 Forbidden'}},true);
  assert.equal((await session.call('list-mail-messages')).isError,true);
  assert.equal(session.status().connected,true);
  workers[0].reply=textResult({error:{code:'InvalidAuthenticationToken',message:'401 Unauthorized'}},true);
  assert.equal(resultValue(await session.call('list-mail-messages')).error,'TOKEN_EXPIRED');
  assert.equal(workers[0].closed,true);
  assert.equal(session.status().connected,false);
});
test('an in-flight To Do write is not replayed on a replacement token', async () => {
  const name = 'create-todo-task';
  const { session, workers } = fixture({ tools: [name], writeTools: [name] });
  try {
    await session.activate(tokenA);
    assert.equal(session.status().readOnly, false);
    let resolveOld;
    workers[0].call = () => new Promise(resolve => { resolveOld = resolve; });
    const oldWrite = session.call(name, { todoTaskListId: 'example', body: { title: 'Example' } });
    await session.activate(tokenB);
    resolveOld(textResult({ error: '401 Unauthorized' }, true));
    assert.equal(resultValue(await oldWrite).error, 'TOKEN_REPLACED');
    assert.equal(session.status().connected, true);
    assert.equal(resultValue(await session.call('delete-todo-task')).error, 'TOOL_NOT_ALLOWED');
  } finally {
    await session.close();
  }
});
test('an old in-flight token failure cannot clear a newly renewed connection',async()=>{
  const {session,workers}=fixture();
  await session.activate(tokenA);
  let resolveOld;
  workers[0].call=()=>new Promise(resolve=>{resolveOld=resolve;});
  const oldRead=session.call('list-mail-messages');
  await session.activate(tokenB);
  resolveOld(textResult({error:'401 Unauthorized'},true));
  assert.equal(resultValue(await oldRead).value[0].id,tokenB);
  assert.equal(session.status().connected,true);
  await session.close();
});
