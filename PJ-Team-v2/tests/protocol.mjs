import fs from 'node:fs'
import vm from 'node:vm'
import assert from 'node:assert/strict'
import {webcrypto} from 'node:crypto'
const html=fs.readFileSync(new URL('../PJ-Team.html',import.meta.url),'utf8')
const src=html.split('<script>')[1].split('</script>')[0]
let state=[],peers={},tick=0
const store=new Map()
function make(slot){
 let elems={},alerts=[],raw=''
 function el(id){return elems[id]??={value:'',checked:false,clientHeight:500,clientWidth:1230,hidden:true,open:false,querySelector:()=>null}}
 let dir={async queryPermission(){return 'granted'},async getFileHandle(file){
 return {async getFile(){
 if(file==='PJ-State.txt')return {lastModified:Date.now(),text:async()=>['PJTEAM-1|B1|'+slot+'|S'+slot+'|'+tick+'|1',...Object.values(peers),...state,'END|'+tick].join('\r\n')+'\r\n'}
 if(!raw){let e=new Error();e.name='NotFoundError';throw e}
 return {text:async()=>raw}},
 async createWritable(){return {async write(s){raw=s},async close(){},async abort(){}}}}}}
 const document={getElementById:el,querySelectorAll:()=>[]}
 const context=vm.createContext({document,alert:s=>alerts.push(s),setInterval:()=>{},window:{crypto:webcrypto,showDirectoryPicker:async()=>dir,addEventListener(){}},showDirectoryPicker:async()=>dir,localStorage:{getItem:k=>store.get(k),setItem:(k,v)=>store.set(k,v)},confirm:()=>true,crypto:webcrypto,structuredClone,queueMicrotask:()=>{}})
 const run=s=>vm.runInContext(s,context)
 run(src);el('teamName').value='利用者'+slot
 function transfer(){
 if(!raw)return
 let lines=raw.split('\n')
 assert.equal(lines.shift(),'PJTEAM-1|B1|'+slot+'|S'+slot)
 assert.equal(lines.pop(),'END')
 peers[slot]=slot+'|'+lines.shift()
 for(let l of lines){assert(l.length<=21000&&/^[\x20-\x7e]+$/.test(l));let rec=slot+'|'+l;if(!state.includes(rec))state.push(rec)}
 tick++}
 return {run,el,alerts,transfer,join:()=>run('joinSession(false)'),poll:()=>run('teamTick()'),task:i=>run('view.map.get('+i+')'),get errors(){return run('pilot.bad')},get sent(){return raw},set sent(v){raw=v}}}
const a=make(1),b=make(2)
await a.join()
assert(a.run('pilot.pending'),a.alerts.join('|')+a.errors)
a.transfer();await a.poll();assert(a.run('pilot.state.doc'))
await b.join();b.transfer();await a.poll()
assert(a.run('pilot.peers.length===1'))
assert(b.run('pilot.state.doc.t.length===7'))
a.run('selected=3;pilot.edit=3');a.el('dlg').open=true
await a.poll();a.transfer();await b.poll()
assert.equal(b.run('allowEdit(3)'),false)
a.el('dlg').open=false;a.run('selected=0');await a.poll();a.transfer();await b.poll()
assert(b.run('allowEdit(3)'))
assert(a.run("patchTask(1,{note:'東京・会議🌸'.repeat(1800)})"))
assert(b.run("patchTask(2,{o:'林',left:1.5})"))
await a.poll();await b.poll();a.transfer();b.transfer();await a.poll();await b.poll()
assert.equal(a.task(2).o,'林');assert.equal(b.task(1).note,'東京・会議🌸'.repeat(1800));assert.equal(a.task(2).r,50)
assert.equal(a.run('pilot.state.conflicts.length'),0)
assert(a.run("patchTask(2,{o:'A'})"))
assert(b.run("patchTask(2,{o:'B'})"))
await a.poll();await b.poll();b.transfer();a.transfer();await b.poll();await a.poll()
for(let pc of [a,b]){
assert.equal(pc.task(2).o,'A')
assert.equal(pc.run('pilot.state.conflicts.length'),1)
assert.equal(pc.run('pilot.state.conflicts[0].ev.changes[0].v.o'),'B')
assert(!pc.run("patchTask(3,{o:'stop'})"))}
a.run("pilot.pending=eventFor({dismiss:pilot.state.conflicts[0].ev.id})")
await a.poll();a.transfer();await a.poll();await b.poll()
assert.equal(b.run('pilot.state.conflicts.length'),0)
assert(b.run("patchTask(2,{o:'再入力'})"))
await b.poll();b.transfer();await a.poll();await b.poll();assert.equal(a.task(2).o,'再入力')
assert.equal(a.run('JSON.stringify(p)'),b.run('JSON.stringify(p)'))
a.el('dlg').open=true
a.run('pilot.edit=3')
assert(b.run("patchTask(2,{o:'中村'})"))
await b.poll();b.transfer();await b.poll();await a.poll()
assert(a.run('pilot.staged'))
assert(a.run("patchTask(3,{o:'佐藤'})"))
a.el('dlg').open=false
await a.poll();a.transfer();await a.poll();await b.poll()
assert.equal(a.task(2).o,'中村')
assert.equal(b.task(3).o,'佐藤')
assert.equal(a.run('JSON.stringify(p)'),b.run('JSON.stringify(p)'))
let backup=state;state=[];await a.poll();assert(a.errors);assert(!a.run('allowEdit(1)'))
state=backup;await a.poll();assert(!a.errors)
let big=make(4);big.run("apply({...p,t:Array.from({length:500},(_,i)=>({i:i+1,n:'試験'+i,o:'担当'+i,d:1,a:'',pre:i>=10?[i-9]:[],r:0}))})")
assert.equal(big.run('p.t.length'),500)
assert(big.run("eventLines({seed:p,id:'test'}).length")>1)
console.log('PASS: protocol simulation, presence, multi-part Unicode, parallel changes, conflicts, recovery, 500 tasks')
const d=make(5)
await d.join()
assert(d.run('remembered.slot===5'))
await d.run('sendState(pilot.conn,true)')
assert(d.sent.endsWith('%22ts%22%3A0%7D\nEND'))
d.run("pilot.conn=null;showDirectoryPicker=()=>{throw Error('unexpected picker')}")
await d.join()
assert(d.run('pilot.conn.slot===5'))
await d.run('sendState(pilot.conn,true)')
d.run('pilot.conn=null')
let unsent=d.sent.replace('\nEND','\nE|missing|0|1|abc\nEND')
d.sent=unsent
await d.join()
assert(!d.run('pilot.conn')&&d.alerts.at(-1).includes('未反映'))
assert.equal(d.sent,unsent)
d.sent='incomplete'
await d.join()
assert(!d.run('pilot.conn')&&d.alerts.at(-1).includes('不完全'))
assert.equal(d.sent,'incomplete')
console.log('PASS: reconnect without picker, exit marker, unconfirmed and damaged records kept')

