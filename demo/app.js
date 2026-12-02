"use strict";
const $ = id => document.getElementById(id);
const source = $("source"), run = $("run"), output = $("output");
const doc = (tag, text) => {const e=document.createElement(tag);e.textContent=text;return e;};
let cases = [], worker, url, busy=false;
function clearResult() {
  output.replaceChildren();
  if (url) URL.revokeObjectURL(url);
  url = null;
}
function linkToFile(row, name) {
  return "./examples/" + row.key + "/" + encodeURIComponent(name);
}
function inputChanged() {
  clearResult();
  const row=cases.find(s=>s.key===source.value);
  $("upload").hidden=Boolean(row);
  $("sample").replaceChildren();
  if(row) {
    const list=doc("ul","");
    for(const name of row.files) {
      const item=doc("li",""), a=doc("a",name);a.href=linkToFile(row,name);a.download=name;
      item.append(a);list.append(item);
    }
    $("sample").append(list);
  }
  $("status").textContent="Готово к запуску.";
  run.disabled=busy||(!row&&$("files").files.length!==3);
}
function finish() {
  busy=false;source.disabled=false;$("files").disabled=false;run.disabled=false;
  if(worker) worker.terminate();
  worker=null;
}
function show(data) {
  if(data.error) { $("status").textContent="Проверьте входные файлы. " + data.error; return; }
  const s=data.summary;
  $("status").textContent="Проверено строк: " + s.rows + ".";
  const metrics=doc("div","");metrics.className="metrics";
  for(const [key,label] of [["normal","В норме"],["exceeded","Превышения"],["exceptions","Исключения"],["questions","Уточнения"]]) {
    const box=doc("div","");box.className="metric";box.append(doc("strong",s[key]),doc("span",label));metrics.append(box);
  }
  url=URL.createObjectURL(new Blob([data.excel],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));
  const a=doc("a","Скачать Сверка.xlsx");a.href=url;a.download="Сверка.xlsx";a.className="download";
  output.append(metrics,a,doc("h3","Черновик уведомления"),doc("p",s.notification));
  if(s.monthly_alerts.length) {
    const details=doc("details",""), list=doc("ul","");
    details.append(doc("summary","Месячные предупреждения · "+s.monthly_alerts.length));
    for(const alert of s.monthly_alerts) list.append(doc("li",alert.store+" · "+alert.period+". "+alert.note));
    details.append(list);output.append(details);
  }
}
run.onclick=async()=>{
  if(busy) return;
  busy=true;run.disabled=true;source.disabled=true;$("files").disabled=true;
  clearResult();$("status").textContent="Загружаем Python и выполняем сверку…";
  try {
    const row=cases.find(s=>s.key===source.value);
    const entries=row? await Promise.all(row.files.map(async name=>{
      const r=await fetch(linkToFile(row,name));if(!r.ok)throw Error("Пример недоступен.");
      return {name,body:await r.arrayBuffer()};
    })): await Promise.all(Array.from($("files").files,async file=>({name:file.name,body:await file.arrayBuffer()})));
    worker=new Worker("worker.js");
    worker.onmessage=e=>{finish();show(e.data);};
    worker.onerror=()=>{finish();show({error:"Не удалось загрузить среду расчёта. Обновите страницу."});};
    worker.postMessage(entries,entries.map(e=>e.body));
  } catch(e) {finish();show({error:e.message});}
};
source.onchange=inputChanged;$("files").onchange=inputChanged;
fetch("./examples.json").then(r=>r.json()).then(data=>{
  cases=data;
  for(const x of [...cases,{key:"upload",title:"Свои три книги Excel"}]) source.add(new Option(x.title,x.key));
  source.value="monthly";source.disabled=false;inputChanged();
}).catch(()=>{$("status").textContent="Не удалось загрузить список примеров.";});
