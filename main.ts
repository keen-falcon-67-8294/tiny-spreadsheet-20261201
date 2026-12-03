import{mkdirSync as md,readdirSync as rd,readFileSync as rf,writeFileSync as wr}from'node:fs';
const{MAKEFUN_INPUT_DIR:I='/input',MAKEFUN_OUTPUT_DIR:O='/output'}=process.env,M=Math;
const E=c=>({e:c}),q=v=>!!v?.e,tp=v=>(typeof v)[0];
const fin=n=>isFinite(n)?n||0:NU,VA=E('#VALUE!'),NA=E('#N/A'),RF=E('#REF!'),NU=E('#NUM!'),DV=E('#DIV/0!'),NM=E('#NAME?');
function N(v){if(q(v))return v;if(v===null)return 0;let t=tp(v);if(t=='b')return v?1:0;if(t=='n')return v;
let s=v.trim();return /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?%?$/i.test(s)?parseFloat(s)/(s.endsWith('%')?100:1):VA}
const T=v=>q(v)?v:v===null?'':tp(v)=='b'?v?'TRUE':'FALSE':tp(v)=='n'?+v.toPrecision(15)+'':v;
function B(v){if(q(v))return v;if(tp(v)=='b')return v;if(v===null)return false;
if(tp(v)=='n')return v!==0;let s=v.toLowerCase();return s=='true'?true:s=='false'?false:VA}
const J=v=>{let n=N(v);return q(n)?n:M.trunc(n)};
function C(a,b){if(a===null)a=b===null?0:tp(b)=='n'?0:tp(b)=='s'?'':false;
if(b===null)b=tp(a)=='n'?0:tp(a)=='s'?'':false;let r='nsb'.indexOf(tp(a))-'nsb'.indexOf(tp(b));if(r)return r;
if(tp(a)=='s'){a=a.toLowerCase();b=b.toLowerCase()}return a<b?-1:a>b?1:0}
function parse(s){let t=[],i=0;
while(i<s.length){let m=s.slice(i).match(/^\s*(\d+(\.\d+)?|"([^"]|"")*"|\$?[A-Za-z][\w$]*|<>|<=|>=|.)/);
if(!m)break;i+=m[0].length;let w=m[1],c=w[0];
t.push(/\d/.test(c)?['n',+w]:c=='"'?['s',w.slice(1,-1).replaceAll('""','"')]:/[a-z$]/i.test(c)?['w',w]:['o',w])}
let p=0;const op=o=>t[p]?.[0]=='o'&&t[p][1]==o;
const rc=w=>{let m=w.match(/^\$?([A-Za-z])\$?(\d+)$/);if(!m)return null;
let r=+m[2];return r<1||r>999?RF:[m[1].charCodeAt(0)%32-1,r]};
function prim(){let x=t[p++];if('ns'.includes(x[0]))return x;
if(x[1]=='('){let v=expr();p++;return v}
if(x[0]=='w'){let u=x[1].toUpperCase();
if(op('(')){p++;let a=[];while(!op(')')){a.push(expr());if(op(','))p++}p++;return['f',u,a]}
if(u=='TRUE')return['b',true];if(u=='FALSE')return['b',false];let r=rc(x[1]);if(!r)return NM;
if(op(':')){p++;let g=rc(t[p++][1]);if(!g||q(r)||q(g))return RF;
return['g',M.min(r[0],g[0]),M.min(r[1],g[1]),M.max(r[0],g[0]),M.max(r[1],g[1])]}
return q(r)?RF:['r',r[0],r[1]]}return VA}
const post=()=>{let v=prim();while(op('%')){p++;v=['%',v]}return v};const un=()=>op('-')?(p++,['u','-',un()]):op('+')?(p++,['u','+',un()]):post();
const bin=(f,ops)=>()=>{let v=f();while(t[p]&&ops.includes(t[p][1])){let o=t[p++][1];v=['o',o,v,f()]}return v};
const expr=bin(bin(bin(bin(bin(un,'^'),'*/'),'+-'),'&'),'=<><><=>=');return expr()}
const rn=(c,r)=>'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[c]+r;function D(n){if(n[0]=='r')return{refs:[rn(n[1],n[2])],w:1,h:1};if(n[0]!='g')return null;
let w=n[3]-n[1]+1,h=n[4]-n[2]+1;return{refs:[...Array(w*h)].map((_,i)=>rn(n[1]+i%w,n[2]+(i/w|0))),w,h}}
function R(n,o){if(Array.isArray(n)){if(n[0]=='r')o.push(rn(n[1],n[2]));
else if(n[0]=='g')o.push(...D(n).refs);else n.forEach(x=>R(x,o))}return o}
for(const id of rd(I)){const cells={},order=[];
for(let line of (rf(I+'/'+id+'/workbook.txt')+'').split('\n')){if(!line)continue;
let k=line.indexOf('\t'),ref=line.slice(0,k),c=line.slice(k+1);if(c[0]=='=')order.push(ref);
cells[ref]=c[0]=='='?{f:parse(c.slice(1))}:{v:c[0]=="'"?c.slice(1):c=='TRUE'?true:c=='FALSE'?false:isNaN(c)?c:+c}}
const cyc={},memo={};
for(let s of order){let seen={},st=R(cells[s].f,[]);
while(st.length){let x=st.pop();if(x==s){cyc[s]=1;break}
if(seen[x]||!cells[x]?.f)continue;seen[x]=1;st.push(...R(cells[x].f,[]))}}
function V(r){if(cyc[r])return E('#CIRC!');if(r in memo)return memo[r];
let c=cells[r];return memo[r]=!c?null:c.f?ev(c.f):c.v}
function L(val,vals,type){let best=-1;
for(let[i,v]of vals.entries()){if(v===null||q(v)||tp(v)!=tp(val))continue;let c=C(v,val);
if(!type&&!c)return i;if(type&&(type>0?c>0:c<0))break;if(type)best=i}return best}
function ev(n){if(q(n))return n;let k=n[0];
if('nsb'.includes(k))return n[1];if(k=='r')return V(rn(n[1],n[2]));if(k=='g')return VA;
if(k=='%'){let a=N(ev(n[1]));return q(a)?a:a/100}
if(k=='u'){let v=ev(n[2]);if(n[1]=='+')return v;let a=N(v);return q(a)?a:a===0?0:-a}
if(k=='o'){let o=n[1],a=ev(n[2]);if(q(a))return a;
if('=<>'.includes(o[0])){let b=ev(n[3]);if(q(b))return b;let c=C(a,b);return{'=':!c,'<>':!!c,'<':c<0,'>':c>0,'<=':c<=0,'>=':c>=0}[o]}
if(o=='&'){let x=T(a),b=ev(n[3]);return q(b)?b:x+T(b)}
let x=N(a);if(q(x))return x;let b=ev(n[3]);if(q(b))return b;let y=N(b);if(q(y))return y;
if(o=='/'&&y===0)return DV;if(o=='^'&&x===0&&y<=0)return y?DV:NU;
return fin({'+':x+y,'-':x-y,'*':x*y,'/':x/y,'^':M.pow(x,y)}[o])}return call(n[1],n[2])}
function call(name,a){let al=a.length,ar=(l,h)=>al<l||al>h;
if(/^(SUM|AVERAGE|MIN|MAX|COUNT|CONCAT)$/.test(name)){if(!al)return VA;
let nums=[],out='',cat=name[5]=='T',cnt=name[2]=='U';
for(let x of a){let d=D(x),vals=d?d.refs.map(V):[ev(x)];
for(let v of vals){if(!cnt&&q(v))return v;if(cat)out+=T(v);
else if(cnt){if(tp(v)=='n'||!d&&(tp(v)=='b'||tp(v)=='s'&&!q(N(v))))nums.push(1)}
else if(d){if(tp(v)=='n')nums.push(v)}else{let m=N(v);if(q(m))return m;nums.push(m)}}}
if(cat)return out;if(cnt)return nums.length;let s=nums.reduce((x,y)=>x+y,0);
return name[0]=='S'?fin(s):name[0]=='A'?nums.length?fin(s/nums.length):DV:nums.length?(name[1]=='I'?M.min(...nums):M.max(...nums)):0}
if(name=='IF'){if(ar(2,3))return VA;let c=B(ev(a[0]));return q(c)?c:c?ev(a[1]):a[2]?ev(a[2]):false}
if(name=='VLOOKUP'){if(ar(3,4))return VA;let v=ev(a[0]);if(q(v))return v;if(v===null)return NA;
let d=D(a[1]);if(!d)return VA;let col=J(ev(a[2]));if(q(col))return col;
let ap=a[3]?B(ev(a[3])):true;if(q(ap))return ap;if(col<1)return VA;if(col>d.w)return RF;
let i=L(v,d.refs.filter((_,j)=>!(j%d.w)).map(V),ap?1:0);return i<0?NA:V(d.refs[i*d.w+col-1])}
if(name=='INDEX'){if(ar(2,3))return VA;let d=D(a[0]);if(!d)return VA;
let r=J(ev(a[1]));if(q(r))return r;let c=1;
if(a[2]){c=J(ev(a[2]));if(q(c))return c}else if(d.h==1&&d.w>1)[c,r]=[r,1];
if(r<1||c<1)return VA;if(r>d.h||c>d.w)return RF;return V(d.refs[(r-1)*d.w+c-1])}
if(name=='MATCH'){if(ar(2,3))return VA;let v=ev(a[0]);if(q(v))return v;if(v===null)return NA;
let d=D(a[1]);if(!d)return VA;let t=a[2]?J(ev(a[2])):1;if(q(t))return t;
if(d.w>1&&d.h>1)return NA;let i=L(v,d.refs.map(V),M.sign(t));return i<0?NA:i+1}
if(/^(LEFT|RIGHT|LEN)$/.test(name)){if(name=='LEN'?al!=1:ar(1,2))return VA;
let s=T(ev(a[0]));if(q(s))return s;if(name=='LEN')return s.length;
let n=a[1]?J(ev(a[1])):1;if(q(n))return n;if(n<0)return VA;return name[0]=='L'?s.slice(0,n):n?s.slice(-n):''}
if(name=='DATE'){if(al!=3)return VA;let x=a.map(z=>J(ev(z))),bad=x.find(q);
if(bad)return bad;if(x[0]<1900||x[0]>9999)return NU;
let ser=Date.UTC(x[0],x[1]-1,x[2])/864e5+25569;return ser<61||ser>2958465?NU:ser}
if(/^(YEAR|MONTH|DAY)$/.test(name)){if(al!=1)return VA;let m=N(ev(a[0]));if(q(m))return m;
let ser=M.floor(m);if(ser<61||ser>2958465)return NU;let d=new Date((ser-25569)*864e5);
return name[0]=='Y'?d.getUTCFullYear():name[0]=='M'?d.getUTCMonth()+1:d.getUTCDate()}
return NM}md(O+'/'+id,{recursive:true});wr(O+'/'+id+'/values.txt',order.map(r=>{let v=V(r);
return r+'\t'+(q(v)?v.e:tp(v)=='s'?JSON.stringify(v):T(v)||'0')+'\n'}).join(''))}
