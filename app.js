                                                                                                       
                                    
                         
const STORE="outlookTemplateManager_v1";
const EXAMPLE         ={id:"example",name:"Przykład – potwierdzenie",subject:"Potwierdzenie – {{klient}} – {{date}}",body:"Dzień dobry,\n\npotwierdzam zgłoszenie **{{numer}}** dla {{klient}}.\n\nPozdrawiam"};
const months=["styczeń","luty","marzec","kwiecień","maj","czerwiec","lipiec","sierpień","wrzesień","październik","listopad","grudzień"];
const rx=/\{\{\s*([\p{L}\p{N}_-]+)\s*\}\}/gu;
function tokens(t         )         {let list=[...new Set(Array.from((t.subject+"\n"+t.body).matchAll(rx),m=>m[1]))]; if(list.includes("period")&&!list.includes("date"))list.unshift("date");return list.filter(x=>x!=="period")}
function firstDay(){const d=new Date();return d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-01"}
function dateParts(x       ,nowYear=new Date().getFullYear()){if(!/^\d{4}-\d{2}-\d{2}$/.test(x))return null;const [y,m,d]=x.split("-").map(Number);if(y<1900||y>9999||m<1||m>12||d<1||d>new Date(y,m,0).getDate())return null;return {date:x.slice(8,10)+"/"+x.slice(5,7)+"/"+x.slice(0,4),period:months[m-1]+" "+(y===nowYear?"br.":y+" r.")}}
function esc(s       ){return s.replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c] ))}
function substitute(s       ,vals       ,encode=(v       )=>v){return s.replace(rx,(_m,k)=>encode(Object.hasOwn(vals,k)?vals[k]:"["+k+"]"))}
function generate(t         ,raw       ,nowYear=new Date().getFullYear()){
 const vals       =Object.assign(Object.create(null),raw);const info=dateParts(raw.date||"",nowYear);if(info){vals.date=info.date;vals.period=info.period}else{delete vals.date;delete vals.period}
 const ready=tokens(t).every(k=>k==="date"?!!info:!!raw[k]?.trim()&&!/YYYYMMDD/i.test(raw[k]));
 const subject=substitute(t.subject,vals).replace(/[\r\n]+/g," ").trim();
 const parts=t.body.split("**");
 const plain=parts.map(p=>substitute(p,vals)).join("");
 const html=parts.map((p,i)=>{const s=substitute(esc(p),vals,esc).replace(/\r?\n/g,"<br>");return i%2===1&&i<parts.length-1?"<strong>"+s+"</strong>":s}).join("");
 return {ready:ready&&subject.length>0&&subject.length<=255,subject,plain,html:"<div>"+html+"</div>"}
}
function validTemplates(raw        )           {const list=Array.isArray(raw)?raw:raw&&typeof raw==="object"&&"templates" in raw?(raw       ).templates:[raw];if(!Array.isArray(list)||list.length<1||list.length>50)throw Error("Nieprawidłowa biblioteka szablonów.");return list.map((x    )=>{if(!x||typeof x.name!=="string"||!x.name.trim()||typeof x.subject!=="string"||!x.subject.trim()||typeof x.body!=="string"||!x.body.trim()||x.name.length>100||x.subject.length>1000||x.body.length>16000)throw Error("Nieprawidłowy szablon: wymagane nazwa, temat i treść.");const labels                      =Object.create(null);if(x.labels&&typeof x.labels==="object")for(const [k,v] of Object.entries(x.labels)){if(typeof v==="string")labels[k]=v.slice(0,100)}return {id:typeof x.id==="string"&&x.id?x.id.slice(0,100):crypto.randomUUID(),name:x.name,subject:x.subject,body:x.body,labels}})}
const $=(id       )=>document.getElementById(id)       ;
let library           =[EXAMPLE],selected="example",editing="example",values       =Object.create(null),inOffice=false,busy=false,inserted=false;
function status(id       ,s       ,error=false){$(id).textContent=s;$(id).classList.toggle("error",error)}
function current(){return library.find(t=>t.id===selected)||library[0]}
function updateChoices(){const sel=$("templates");sel.replaceChildren();for(const t of library){const opt=document.createElement("option");opt.value=t.id;opt.textContent=t.name;sel.appendChild(opt)}if(!library.some(t=>t.id===selected))selected=library[0].id;sel.value=selected}
function resetFields(){values=Object.create(null);inserted=false;const box=$("fields");box.replaceChildren();const t=current();for(const k of tokens(t)){const label=document.createElement("label"),inp=document.createElement("input");inp.id="value_"+k;label.htmlFor=inp.id;label.textContent=t.labels?.[k]||({date:"Data w temacie",invoice:"Numer faktury"}                         )[k]||k;inp.type=k==="date"?"date":"text";inp.maxLength=500;inp.autocomplete="off";if(k==="date")inp.value=firstDay();values[k]=inp.value;inp.addEventListener("input",()=>{values[k]=inp.value;render()});box.append(label,inp)}if(tokens(t).length===0){const p=document.createElement("p");p.className="muted";p.textContent="Ten szablon nie ma pól do uzupełnienia.";box.append(p)}render()}
function render(){const m=generate(current(),values);$("subject").textContent=m.subject;$("body").innerHTML=m.html;$("insert").disabled=!inOffice||!m.ready||busy||inserted;$("copySubject").disabled=!m.ready;$("copyBody").disabled=!m.ready}
function showEditor(t              ){editing=t?.id||"";$("name").value=t?.name||"";$("editSubject").value=t?.subject||"";$("editBody").value=t?.body||"";$("remove").disabled=!editing||library.length===1}
function activate(id       ){selected=id;updateChoices();resetFields();showEditor(current())}
function storagePayload(items           ){const str=JSON.stringify(items);if(new TextEncoder().encode(str).length>24576)throw Error("Biblioteka przekracza bezpieczny limit 24 KB. Usuń niepotrzebne szablony.");return str}
function saveLibrary(items           ){storagePayload(items);library=items;if(!inOffice){status("storageStatus","Podgląd poza Outlookiem: wyeksportuj bibliotekę przed zamknięciem.");return}
 try{Office.context.roamingSettings.set(STORE,JSON.stringify(items));Office.context.roamingSettings.saveAsync((r    )=>status("storageStatus",r.status===Office.AsyncResultStatus.Succeeded?"Biblioteka zapisana na koncie Outlook.":"Nie zapisano na koncie: "+r.error?.message,r.status!==Office.AsyncResultStatus.Succeeded))}catch(e){status("storageStatus","Nie zapisano: "+String(e),true)}}
function download(name       ,data       ,type       ){const url=URL.createObjectURL(new Blob([data],{type}));const a=document.createElement("a");a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000)}
function officeCall(run                                    )             {return new Promise((resolve,reject)=>{run((r    )=>r.status===Office.AsyncResultStatus.Succeeded?resolve(r.value):reject(Error(r.error?.message||"Błąd Office.js")))})}
async function insert(){const m=generate(current(),values);if(!inOffice||!m.ready||busy||inserted)return;busy=true;render();let subjectChanged=false;try{const item=Office.context.mailbox.item;const type=await officeCall(cb=>item.body.getTypeAsync(cb));await officeCall(cb=>item.subject.setAsync(m.subject,cb));subjectChanged=true;const isHtml=type===Office.CoercionType.Html;await officeCall(cb=>item.body.prependAsync(isHtml?m.html+"<br>":m.plain+"\r\n\r\n",{coercionType:isHtml?Office.CoercionType.Html:Office.CoercionType.Text},cb));inserted=true;status("status","Wstawiono temat i treść. Sprawdź odbiorcę, załącznik i podpis przed wysłaniem.")}catch(e){status("status",(subjectChanged?"Temat ustawiono, ale nie udało się dodać treści: ":"Nie udało się wstawić: ")+String(e),true)}finally{busy=false;render()}}
async function copyText(s       ){try{await navigator.clipboard.writeText(s);status("status","Skopiowano.")}catch{status("status","Nie udało się skopiować automatycznie. Zaznacz tekst w podglądzie.",true)}}
async function copyBody(){const m=generate(current(),values);try{await navigator.clipboard.write([new ClipboardItem({"text/html":new Blob([m.html],{type:"text/html"}),"text/plain":new Blob([m.plain],{type:"text/plain"})})]);status("status","Skopiowano treść z formatowaniem.")}catch{await copyText(m.plain)}}
function init(){
 activate(selected);
 $("templates").addEventListener("change",()=>activate($("templates").value));
 $("fields").addEventListener("submit",(e      )=>e.preventDefault());
 $("new").onclick=()=>{$("editor").open=true;showEditor(null);$("name").focus()};
 $("save").onclick=()=>{try{const previous=library.find(t=>t.id===editing);const t=validTemplates({id:editing||crypto.randomUUID(),name:$("name").value,subject:$("editSubject").value,body:$("editBody").value,labels:previous?.labels})[0];saveLibrary([...library.filter(x=>x.id!==t.id),t]);activate(t.id)}catch(e){status("storageStatus",String(e),true)}};
 $("remove").onclick=()=>{if(library.length<=1||!editing)return;try{saveLibrary(library.filter(t=>t.id!==editing));activate(library[0].id)}catch(e){status("storageStatus",String(e),true)}};
 $("import").onclick=()=>$("file").click();$("file").onchange=async()=>{try{const f=$("file").files?.[0];if(!f)return;if(f.size>100000)throw Error("Plik jest zbyt duży.");const imported=validTemplates(JSON.parse(await f.text()));const merged=new Map(library.map(t=>[t.id,t]));for(const t of imported)merged.set(t.id,t);saveLibrary([...merged.values()]);activate(imported[0].id)}catch(e){status("storageStatus","Import nieudany: "+String(e),true)}finally{$("file").value=""}};
 $("export").onclick=()=>download("szablony-outlook.json",JSON.stringify({templates:library},null,2),"application/json");
 $("insert").onclick=insert;$("copySubject").onclick=()=>copyText(generate(current(),values).subject);$("copyBody").onclick=copyBody;
 try{if(typeof Office!=="undefined")Office.onReady((info    )=>{inOffice=info.host===Office.HostType.Outlook&&!!Office.context.mailbox?.item?.subject?.setAsync;$("mode").textContent=inOffice?"Połączono z Outlookiem":"Tryb podglądu poza Outlookiem";if(inOffice){const data=Office.context.roamingSettings.get(STORE);if(data){try{library=validTemplates(JSON.parse(data));activate(library[0].id)}catch(e){status("storageStatus","Nie odczytano biblioteki: "+String(e),true)}}}render()});else $("mode").textContent="Tryb podglądu – Office.js niedostępne"}catch(e){status("status","Nie udało się uruchomić Office.js: "+String(e),true)}
}
if(typeof document!=="undefined")init();
