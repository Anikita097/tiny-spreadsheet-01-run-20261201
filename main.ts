import f from'node:fs';
const E=c=>({e:c}),e=v=>v&&typeof v.e=='string',F=x=>e(x)?x:isFinite(x)?x:E('#NUM!'),R=/^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*(%?)\s*$/;
let m,u;
const N=v=>typeof v=='number'?v:v===null?0:e(v)?v:typeof v=='boolean'?+v:(m=R.exec(v))?m[2]?+m[1]/100:+m[1]:E('#VALUE!');
const T=v=>typeof v=='string'?v:v===null?'':e(v)?v:typeof v=='boolean'?(v?'TRUE':'FALSE'):v===0?'0':String(+v.toPrecision(15));
const B=v=>typeof v=='boolean'?v:e(v)?v:v===null?false:typeof v=='number'?v!==0:(u=v.toUpperCase())=='TRUE'?true:u=='FALSE'?false:E('#VALUE!');
const K=v=>typeof v=='number'?0:typeof v=='string'?1:2;
const z=(v,w)=>v===null?(typeof w=='number'?0:typeof w=='string'?'':false):v;
const O=(a,b)=>{a=z(a,b);b=z(b,a);const x=K(a),y=K(b);if(x!=y)return x<y?-1:1;if(x==1){const s=a.toLowerCase(),t=b.toLowerCase();return s<t?-1:s>t?1:0}return a<b?-1:a>b?1:0};
const TR=/\s*(?:(\d+(?:\.\d+)?)|("(?:[^"]|"")*")|(\$?[A-Z]\$?\d+(?::\$?[A-Z]\$?\d+)?)(?![\w.(])|([A-Za-z_][\w.]*)|(<>|<=|>=|[-+*/^&=<>%(),]))/y;
function tk(s){const o=[];let i=0;for(;i<s.length;){TR.lastIndex=i;const m=TR.exec(s);if(!m)break;i=TR.lastIndex;o.push(m[1]?['l',+m[1]]:m[2]?['l',m[2].slice(1,-1).replaceAll('""','"')]:m[3]?['r',m[3].replaceAll('$','')]:m[4]?['w',m[4].toUpperCase()]:['o',m[5]])}return o}
function ps(s){const t=tk(s);let i=0;const q=v=>t[i]&&t[i][0]=='o'&&t[i][1]==v;
const bn=(n,o)=>()=>{let a=n();while(t[i]&&t[i][0]=='o'&&o.includes(t[i][1])){const p=t[i++][1];a=['b',p,a,n()]}return a};
const pr=()=>{const k=t[i++];if(!k)throw 0;if(k[0]=='l')return k;if(k[0]=='r'){const p=k[1].split(':'),c=z=>[z.charCodeAt(0)-64,+z.slice(1)],a=c(p[0]);if(p.length<2)return['r',a[0],a[1]];const b=c(p[1]);return['g',Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[0],b[0]),Math.max(a[1],b[1])]}if(k[0]=='w'){if(q('(')){i++;const a=[];if(!q(')')){a.push(cp());while(q(',')){i++;a.push(cp())}}if(!q(')'))throw 0;i++;return['f',k[1],a]}return k}if(k[1]=='('){const a=cp();if(!q(')'))throw 0;i++;return a}throw 0};
const un=()=>{if(q('-')||q('+'))return['u',t[i++][1],un()];return pr()};
const pc=()=>{let a=un();while(q('%')){i++;a=['p',a]}return a};
let cp=pc;for(const o of['^','*/','+-','&','=<><><=>='])cp=bn(cp,o);
const w=cp();if(i<t.length)throw 0;return w}
const cf=s=>s[0]=="'"?s.slice(1):s=='TRUE'?true:s=='FALSE'?false:/^-?\d+(\.\d+)?$/.test(s)?+s:s;
const M=v=>e(v)?v.e:typeof v=='boolean'?(v?'TRUE':'FALSE'):typeof v=='string'?JSON.stringify(v):v===null?'0':String(v||0);
const{MAKEFUN_INPUT_DIR:DI='/input',MAKEFUN_OUTPUT_DIR:DO='/output'}=process.env;
for(const id of f.readdirSync(DI).sort()){const p=DI+'/'+id+'/workbook.txt';const cells=[];for(const line of f.readFileSync(p,'utf8').split('\n')){if(!line)continue;const y=line.split('\t');cells.push({ref:y[0],c:y[0].charCodeAt(0)-64,r:+y[0].slice(1),content:y[1]})}
const at=[];
for(const{c,r,content}of cells){const y=content.startsWith('=');at[r*32+c]={c,r,f:y,ast:y?ps(content.slice(1)):null,v:y?undefined:cf(content)}}
const fs=at.filter(x=>x&&x.f),D=new Map();
for(const y of fs){const o=new Set(),w=n=>{if(n[0]=='r'){const g=at[n[2]*32+n[1]];if(g&&g.f)o.add(g)}else if(n[0]=='g'){for(const g of fs)if(g.c>=n[1]&&g.c<=n[3]&&g.r>=n[2]&&g.r<=n[4])o.add(g)}else for(const x of n)if(Array.isArray(x))w(x)};w(y.ast);D.set(y,[...o])}
const ci=new Set();
for(const y of fs){const s=new Set,q=[y];let h=0;while(q.length&&!h){const w=q.pop();if(s.has(w))continue;s.add(w);for(const x of D.get(w))if(x===y)h=1;else q.push(x)}if(h)ci.add(y)}
const V=(c,r)=>{const x=at[r*32+c];if(!x||!x.f)return x?x.v:null;if(ci.has(x))return E('#CIRC!');if(x.v===undefined){x.v=ev(x.ast);if(x.v===null)x.v=0}return x.v};
const Q=n=>n[0]=='g'?n:n[0]=='r'?['g',n[1],n[2],n[1],n[2]]:null;
const C=q=>{const o=[];for(let r=q[2];r<=q[4];r++)for(let c=q[1];c<=q[3];c++)o.push(V(c,r));return o};
const U=a=>{const o=[];for(const g of a){const q=Q(g),vs=q?C(q):[ev(g)];for(let v of vs){if(!q)v=N(v);if(e(v))return v;if(typeof v=='number')o.push(v)}}return o};
const L=(v,l,t)=>{let h=-1;for(let k=0;k<l.length;k++){const x=l[k];if(x===null||e(x)||K(x)!=K(v))continue;const o=O(x,v);if(!t){if(!o)return k}else if(t==1?o<=0:o>=0)h=k;else break}return h};
const W=v=>e(v)?v:v|0;
function J(a,lf){const t=T(ev(a[0]));if(e(t))return t;const n=a.length==2?W(N(ev(a[1]))):1;if(e(n))return n;if(n<0)return E('#VALUE!');return lf?t.slice(0,n):n==0?'':t.slice(-n)}
function P(a,k){let n=N(ev(a[0]));if(e(n))return n;n|=0;if(n<61||n>2958465)return E('#NUM!');const d=new Date(Date.UTC(1899,11,30)+n*864e5);return[d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate()][k]}
const FN={
SUM:a=>{const x=U(a);return e(x)?x:F(x.reduce((s,v)=>s+v,0))},
AVERAGE:a=>{const x=U(a);return e(x)?x:x.length?F(x.reduce((s,v)=>s+v,0)/x.length):E('#DIV/0!')},
MIN:a=>{const x=U(a);return e(x)?x:x.length?Math.min(...x):0},
MAX:a=>{const x=U(a);return e(x)?x:x.length?Math.max(...x):0},
COUNT:a=>{let n=0;for(const g of a){const q=Q(g);if(q){for(const v of C(q))n+=typeof v=='number'}else{const v=ev(g);n+=typeof v=='number'||typeof v=='boolean'||(typeof v=='string'&&!e(N(v)))}}return n},
IF:a=>{const c=B(ev(a[0]));if(e(c))return c;return c?ev(a[1]):a.length==3?ev(a[2]):false},
VLOOKUP:a=>{const v=ev(a[0]);if(e(v))return v;if(v===null)return E('#N/A');const q=Q(a[1]);if(!q)return E('#VALUE!');const cl=W(N(ev(a[2])));if(e(cl))return cl;const ap=a.length==4?B(ev(a[3])):true;if(e(ap))return ap;if(cl<1||cl>q[3]-q[1]+1)return E(cl<1?'#VALUE!':'#REF!');const k=L(v,C(['g',q[1],q[2],q[1],q[4]]),ap?1:0);return k<0?E('#N/A'):V(q[1]+cl-1,q[2]+k)},
INDEX:a=>{const q=Q(a[0]);if(!q)return E('#VALUE!');let rw=W(N(ev(a[1])));if(e(rw))return rw;let cl=1;if(a.length==3){cl=W(N(ev(a[2])));if(e(cl))return cl}else if(q[2]==q[4]&&q[3]>q[1]){cl=rw;rw=1}if(rw<1||cl<1||rw>q[4]-q[2]+1||cl>q[3]-q[1]+1)return E(rw<1||cl<1?'#VALUE!':'#REF!');return V(q[1]+cl-1,q[2]+rw-1)},
MATCH:a=>{const v=ev(a[0]);if(e(v))return v;if(v===null)return E('#N/A');const q=Q(a[1]);if(!q)return E('#VALUE!');let t=1;if(a.length==3){t=W(N(ev(a[2])));if(e(t))return t;t=Math.sign(t)}if(q[2]!=q[4]&&q[1]!=q[3])return E('#N/A');const k=L(v,C(q),t);return k<0?E('#N/A'):k+1},
CONCAT:a=>{let s='';for(const g of a){const q=Q(g);for(const v of q?C(q):[ev(g)]){const t=T(v);if(e(t))return t;s+=t}}return s},
LEFT:a=>J(a,1),RIGHT:a=>J(a,0),
LEN:a=>{const t=T(ev(a[0]));return e(t)?t:t.length},
DATE:a=>{const p=a.map(g=>W(N(ev(g))));const y=p.find(e);if(y)return y;if(p[0]<1900||p[0]>9999)return E('#NUM!');const s=(Date.UTC(p[0],p[1]-1,p[2])-Date.UTC(1899,11,30))/864e5;return s<61||s>2958465?E('#NUM!'):s},
YEAR:a=>P(a,0),MONTH:a=>P(a,1),DAY:a=>P(a,2)};
function bn2(op,a,b){
if(op=='&'){const s=T(a);if(e(s))return s;const t=T(b);return e(t)?t:s+t}
if(op[0]=='='||op[0]=='<'||op[0]=='>'){if(e(a))return a;if(e(b))return b;const o=O(a,b);return({'=':o==0,'<>':o!=0,'<':o<0,'>':o>0,'<=':o<=0,'>=':o>=0})[op]}
const x=N(a);if(e(x))return x;const y=N(b);if(e(y))return y;
if(op=='+')return F(x+y);if(op=='-')return F(x-y);if(op=='*')return F(x*y);
if(op=='/')return y==0?E('#DIV/0!'):F(x/y);
if(x==0&&y<=0)return E(y==0?'#NUM!':'#DIV/0!');
const p=x**y;return p!=p?E('#NUM!'):F(p)}
function ev(n){switch(n[0]){
case 'l':return n[1];
case 'r':return V(n[1],n[2]);
case 'g':return E('#VALUE!');
case 'w':return n[1]=='TRUE'?true:n[1]=='FALSE'?false:E('#NAME?');
case 'u':{const v=ev(n[2]);if(n[1]=='+')return v;const x=N(v);return e(x)?x:x==0?0:-x}
case 'p':{const x=N(ev(n[1]));return e(x)?x:x/100}
case 'f':{const f=FN[n[1]];return f?f(n[2]):E('#NAME?')}
case 'b':return bn2(n[1],ev(n[2]),ev(n[3]))}}
f.mkdirSync(DO+'/'+id,{recursive:true});f.writeFileSync(DO+'/'+id+'/values.txt',cells.filter(x=>x.content.startsWith('=')).map(x=>x.ref+'\t'+M(V(x.c,x.r))+'\n').join(''))}
