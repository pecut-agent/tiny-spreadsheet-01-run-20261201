import{mkdirSync,readdirSync,readFileSync,writeFileSync}from'node:fs';
const I=process.env.MAKEFUN_INPUT_DIR??'/input',O=process.env.MAKEFUN_OUTPUT_DIR??'/output';
const X=c=>({e:c}),[DV,VA,RF,NM,NA,NU,CI]='#DIV/0!|#VALUE!|#REF!|#NAME?|#N/A|#NUM!|#CIRC!'.split('|').map(X);
const E=v=>v!==null&&typeof v=='object',N=v=>typeof v=='number',S=v=>typeof v=='string',B=v=>typeof v=='boolean',M=Math,q=v=>{if(E(v))throw v;return v};
const tn=v=>{if(E(v))throw v;if(N(v))return v;if(B(v))return v?1:0;if(v===null)return 0;let s=v.trim();if(!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*%?$/.test(s))throw VA;let x=+s;if(s.endsWith('%'))x=+s.slice(0,-1)/100;if(!isFinite(x))throw NU;return x};
const tt=v=>S(v)?v:v===null?'':B(v)?(v?'TRUE':'FALSE'):v==0?'0':+v.toPrecision(15)+'';
const tb=v=>{if(E(v))throw v;if(B(v))return v;if(N(v))return v!=0;if(v===null)return false;let s=v.toLowerCase();if(s=='true'||s=='false')return s=='true';throw VA};
const ty=v=>N(v)?0:S(v)?1:2;
const cp=(a,b)=>{if(a===null)a=b===null?0:N(b)?0:S(b)?'':false;if(b===null)b=N(a)?0:S(a)?'':false;let x=ty(a),y=ty(b);if(x!=y)return x<y?-1:1;if(x==1){a=a.toLowerCase();b=b.toLowerCase()}return a<b?-1:a>b?1:0};
const parse=s=>{let p=0,rs=[];const w=()=>{while(s[p]==' ')p++},mt=r=>{let m=r.exec(s.slice(p));if(m)p+=m[0].length;return m};
function ex(m){let l=sg();while(1){w();let o=s[p];if(o=='<'&&s[p+1]=='>')o='<>';else if((o=='<'||o=='>')&&s[p+1]=='=')o+='=';let r=o=='^'?5:'*/'.includes(o)?4:'+-'.includes(o)?3:o=='&'?2:'=<>'.includes(o?.[0])?1:0;if(!r||r<m)return l;p+=o.length;l=['o',o,l,ex(r+1)]}}
function sg(){w();let o=s[p];if('+-'.includes(o)){p++;return['u',o,sg()]}let n=pr();while(w(),s[p]=='%'){p++;n=['u','%',n]}return n}
function rf(){let m=mt(/^\$?([A-Za-z])\$?(\d+)/);return m&&[(m[1].charCodeAt(0)&31)-1,+m[2]]}
function pr(){w();let c=s[p];
if(c=='('){p++;let n=ex(1);p++;return n}
if(c=='"')return mt(/^"((?:[^"]|"")*)"/)[1].replace(/""/g,'"');
if(/\d/.test(c))return+mt(/^\d+(\.\d+)?/)[0];
let r=rf();if(r){w();let n;if(s[p]==':'){p++;w();let z=rf();n=['g',M.min(r[0],z[0]),M.min(r[1],z[1]),M.max(r[0],z[0]),M.max(r[1],z[1])]}else n=['r',r[0],r[1]];rs.push(n);return n}
let n=mt(/^[A-Za-z]\w*/)[0].toUpperCase();w();
if(s[p]=='('){p++;let a=[];w();if(s[p]==')')p++;else{do a.push(ex(1));while(s[p]==','&&p++);p++}return['f',n,a]}
return n=='TRUE'||n=='FALSE'?n=='TRUE':NM}
return[ex(1),rs]};
const lk=(v,vs,t)=>{let a=-1,u=ty(v);for(let i=0;i<vs.length;i++){let c=vs[i];if(c===null||E(c)||ty(c)!=u)continue;let k=cp(c,v);if(!t){if(!k)return i}else if(t>0){if(k>0)break;a=i}else{if(k<0)break;a=i}}return a};
const R=n=>Array.isArray(n)&&'rg'.includes(n[0]),dim=n=>n[0]=='r'?[1,1]:[n[3]-n[1]+1,n[4]-n[2]+1];
const book=id=>{let C={},F=[];
for(let ln of readFileSync(I+'/'+id+'/workbook.txt','utf8').split('\n')){if(!ln)continue;let t=ln.indexOf('\t'),ref=ln.slice(0,t),ct=ln.slice(t+1),col=(ref.charCodeAt(0)&31)-1,row=+ref.slice(1),key=col+','+row;
if(ct[0]=='='){let a;try{a=parse(ct.slice(1))}catch{a=[['g',0,1,0,1],[]]}C[key]=a[0];F.push([ref,key,col,row,a[1]])}else C[key]=ct[0]=="'"?ct.slice(1):ct=='TRUE'||ct=='FALSE'?ct=='TRUE':/^-?\d+(\.\d+)?$/.test(ct)?+ct:ct}
let G={};for(let f of F)G[f[1]]=new Set();
for(let f of F){let es=G[f[1]];for(let n of f[4]){if(n[0]=='r'){let k=n[1]+','+n[2];if(G[k])es.add(k)}else for(let g of F)if(g[2]>=n[1]&&g[2]<=n[3]&&g[3]>=n[2]&&g[3]<=n[4])es.add(g[1])}}
let Y={};for(let f of F){let st=[...G[f[1]]],sn={};while(st.length){let x=st.pop();if(x==f[1]){Y[f[1]]=1;break}if(sn[x])continue;sn[x]=1;for(let y of G[x])st.push(y)}}
function gc(c,r){let k=c+','+r,cl=C[k];if(cl===undefined)return null;if(!Array.isArray(cl))return cl;if(Y[k])return CI;let v;try{v=ev(cl)}catch(e){v=e&&e.e?e:VA}if(v===null)v=0;C[k]=v;return v}
function rc(n){if(n[0]=='r')return[[n[1],n[2]]];let a=[];for(let r=n[2];r<=n[4];r++)for(let c=n[1];c<=n[3];c++)a.push([c,r]);return a}
function ev(n){if(!Array.isArray(n))return n;let t=n[0];if(t=='r')return gc(n[1],n[2]);if(t=='g')throw VA;
if(t=='u'){if(n[1]=='+')return ev(n[2]);let x=tn(ev(n[2]));return n[1]=='%'?x/100:-x||0}
if(t=='f')return call(n[1],n[2]);
let op=n[1];
if('+-*/^'.includes(op)){let a=tn(ev(n[2])),b=tn(ev(n[3]));if(op=='/'&&b==0)throw DV;if(op=='^'&&a==0&&b<=0)throw b==0?NU:DV;let x=op=='+'?a+b:op=='-'?a-b:op=='*'?a*b:op=='/'?a/b:M.pow(a,b);if(!isFinite(x))throw NU;return x}
if(op=='&')return tt(q(ev(n[2])))+tt(q(ev(n[3])));
let k=cp(q(ev(n[2])),q(ev(n[3])));return{'=':k==0,'<>':k!=0,'<':k<0,'>':k>0,'<=':k<=0,'>=':k>=0}[op]}
function each(a,f){for(let g of a)if(R(g)){for(let[x,y]of rc(g))f(gc(x,y),1)}else f(ev(g),0)}
function call(nm,a){let L=a.length,iv=i=>M.trunc(tn(ev(a[i])));
if(/^(SUM|AVERAGE|MIN|MAX)$/.test(nm)){let vs=[];each(a,(v,r)=>{if(r){q(v);N(v)&&vs.push(v)}else vs.push(tn(v))});
if(nm=='MIN'||nm=='MAX')return vs.length?nm=='MIN'?M.min(...vs):M.max(...vs):0;
let s=vs.reduce((p,z)=>p+z,0);if(!isFinite(s))throw NU;return nm=='SUM'?s:vs.length?s/vs.length:DV}
if(nm=='COUNT'){let c=0;for(let g of a){if(R(g)){for(let[x,y]of rc(g))N(gc(x,y))&&c++}else try{let v=ev(g);if(N(v)||B(v))c++;else if(S(v)){tn(v);c++}}catch{}}return c}
if(nm=='CONCAT'){let o='';each(a,v=>o+=tt(q(v)));return o}
if(nm=='IF'){if(L<2||L>3)throw VA;return tb(ev(a[0]))?ev(a[1]):L>2?ev(a[2]):false}
if(nm=='VLOOKUP'){if(L<3||L>4)throw VA;let v=q(ev(a[0]));if(v===null)throw NA;if(!R(a[1]))throw VA;let col=iv(2),ap=L>3?tb(ev(a[3])):true,[w,h]=dim(a[1]),oc=a[1][1],or=a[1][2];if(col<1||col>w)throw col<1?VA:RF;let fs=[];for(let r=0;r<h;)fs.push(gc(oc,or+r++));let i=lk(v,fs,ap?1:0);return i<0?NA:gc(oc+col-1,or+i)}
if(nm=='INDEX'){if(L<2||L>3)throw VA;if(!R(a[0]))throw VA;let[w,h]=dim(a[0]),oc=a[0][1],or=a[0][2],x=iv(1),y=L>2?iv(2):0,r=L>2?x:h==1&&w>1?1:x,c=L>2?y:h==1&&w>1?x:1;if(r<1||c<1||r>h||c>w)throw r<1||c<1?VA:RF;return gc(oc+c-1,or+r-1)}
if(nm=='MATCH'){if(L<2||L>3)throw VA;let v=q(ev(a[0]));if(v===null)throw NA;if(!R(a[1]))throw VA;let t=L>2?iv(2):1,[w,h]=dim(a[1]);if(w>1&&h>1)throw NA;let i=lk(v,rc(a[1]).map(([x,y])=>gc(x,y)),M.sign(t));return i<0?NA:i+1}
if(nm=='LEFT'||nm=='RIGHT'){if(L<1||L>2)throw VA;let s=tt(q(ev(a[0]))),n=L>1?iv(1):1;if(n<0)throw VA;return nm=='LEFT'?s.slice(0,n):s.slice(M.max(0,s.length-n))}
if(nm=='LEN'){if(L!=1)throw VA;return tt(q(ev(a[0]))).length}
if(nm=='DATE'){if(L!=3)throw VA;let y=iv(0),m=iv(1),d=iv(2);if(y<1900||y>9999)throw NU;let tm=y*12+m-1,yy=M.floor(tm/12),dt=new Date(0);dt.setUTCFullYear(yy,tm-yy*12,1);let s=dt/864e5+25569+d-1;return s>=61&&s<=2958465?s:NU}
if(/^(YEAR|MONTH|DAY)$/.test(nm)){if(L!=1)throw VA;let s=M.floor(tn(ev(a[0])));if(s<61||s>2958465)throw NU;let d=new Date((s-25569)*864e5);return nm=='YEAR'?d.getUTCFullYear():nm=='MONTH'?d.getUTCMonth()+1:d.getUTCDate()}
return NM}
const fmt=v=>E(v)?v.e:N(v)?isFinite(v)?String(v):'#NUM!':B(v)?(v?'TRUE':'FALSE'):JSON.stringify(v);
return F.map(f=>f[0]+'\t'+fmt(gc(f[2],f[3]))+'\n').join('')};
for(let id of readdirSync(I)){let o='';try{o=book(id)}catch{}mkdirSync(O+'/'+id,{recursive:true});writeFileSync(O+'/'+id+'/values.txt',o)}
