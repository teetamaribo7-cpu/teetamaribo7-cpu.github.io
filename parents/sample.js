function memEnv(hmac){ var T={},C={}; Object.keys(TABLES).forEach(function(t){T[t]=[]}); var n=0;
 return {T:T,C:C,rows:function(t){return T[t].map(function(o,i){return Object.assign({},o,{_r:i})})},add:function(t,l){l.forEach(function(o){var r={};TABLES[t].forEach(function(k){r[k]=String(o[k]==null?'':o[k])});T[t].push(r)})},set:function(t,o){var r={};TABLES[t].forEach(function(k){r[k]=String(o[k]==null?'':o[k])});T[t][o._r]=r},del:function(t,o){T[t].splice(o._r,1)},hmac:hmac,
 uuid:function(){return crypto.randomUUID()},now:function(){return new Date().toISOString()},cacheGet:function(k){return C[k]||null},cacheSet:function(k,v){C[k]=v},cacheDel:function(k){delete C[k]},lock:function(f){return f()},oops:function(e){console.error(e)}} }
// Made-up students for the sample page only.
window.sampleApi = function(){
  function weak(s){ var o='',h=2166136261; for(var k=0;k<8;k++){ for(var i=0;i<s.length;i++) h=Math.imul(h^s.charCodeAt(i),16777619)+k|0; o+=('0000000'+(h>>>0).toString(16)).slice(-8); } return o; } // sample only, not used live
  var E = memEnv(weak), api = makeApi(E), iso=function(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')};
  E.add('Settings',[{key:'Setup code',value:'sample00'}]);
  var t = api({action:'setup',code:'sample00',username:'admin1',name:'Teeta Maribo',password:'sample-pass'}).token, a=function(x,o){return api(Object.assign({action:x,token:t},o))};
  var N=['Sample Aana,Student,Form 5A','Sample Beia,Student,Form 5A','Sample Kaure,Student,Form 5A','Sample Mere,Student,Form 5A','Sample Rui,Student,Form 5A','Sample Tebora,Student,Form 5A','Sample Tiaon,Student,Form 6B','Sample Uriam,Student,Form 6B'];
  a('addStudents',{list:N.map(function(x){x=x.split(',');return{first:x[0],last:x[1],cls:x[2]}})});
  a('addUser',{role:'teacher',username:'teacher1',name:'Sample Teacher',links:[{cls:'Form 5A',subject:'Biology'},{cls:'Form 5A',subject:'Physics'}]});
  a('addUser',{role:'parent',username:'parent1',name:'Sample Parent',links:['S0001','S0007']});
  ['teacher1','parent1'].forEach(function(u){var r=a('resetPw',{username:u}),l=api({action:'login',username:u,password:r.password});api({action:'changePw',token:l.token,old:r.password,password:'sample-pass'})});
  var d=new Date(),n=0; while(n<38){ d.setDate(d.getDate()-1); if(d.getDay()%6===0) continue; n++; var m={}; for(var i=1;i<7;i++) m['S000'+i]=(n*i)%17===5?'S':(n*i)%23===7?'A':(n+i)%29===3?'E':'P'; a('saveAtt',{cls:'Form 5A',date:iso(d),marks:m}); a('saveAtt',{cls:'Form 6B',date:iso(d),marks:{S0007:n%19===4?'A':'P',S0008:'P'}}); }
  var q=new Date(),term=q.getFullYear()+' Term '+(q.getMonth()<4?1:q.getMonth()<8?2:3), back=function(x){var z=new Date();z.setDate(z.getDate()-x);return iso(z)};
  [['Biology','Test','Cells and transport',20,40,[16,12,18,9,14,11]],['Biology','Assignment','Plant nutrition report',30,24,[25,20,27,18,22,24]],['Biology','Exam','Term exam',100,8,[74,58,86,43,66,61]],['Physics','Test','Forces and motion',25,30,[15,19,21,12,17,20]],['Physics','Exam','Term exam',100,6,[63,71,80,48,59,77]]].forEach(function(w){var m={};w[5].forEach(function(v,i){m['S000'+(i+1)]=v});a('saveMarks',{cls:'Form 5A',subject:w[0],term:term,type:w[1],title:w[2],max:w[3],date:back(w[4]),marks:m})});
  a('saveMarks',{cls:'Form 6B',subject:'Biology',term:term,type:'Exam',title:'Term exam',max:100,date:back(7),marks:{S0007:81,S0008:69}});
  a('saveComments',{cls:'Form 5A',subject:'Biology',term:term,comments:{S0001:'Works hard and asks good questions. Please practise drawing and labelling diagrams.'}});
  return api; };
