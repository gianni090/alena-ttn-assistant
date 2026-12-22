export default function render({parentElement, data, setTriggerValue}) {
  const panel = parentElement.querySelector(".folder");
  const input = panel.querySelector("input");
  const button = panel.querySelector("button");
  const status = panel.querySelector("output");
  const limit = 16 * 1024 * 1024;
  const state = panel.folderState ??= {files:new Map(), generation:null, request:null};
  const report = text => {status.textContent = text;};
  if (!("webkitdirectory" in input)) {
    report("Браузер не поддерживает выбор папок. Откройте сайт в Edge или Chrome либо выберите другой способ загрузки.");
    button.disabled = true;
    return;
  }
  button.onclick = () => input.click();
  input.onchange = () => {
    if (!input.files.length) return;
    const files = new Map(), list = [], seen = new Set();
    let skipped = 0, links = 0;
    for (const file of input.files) {
      const path = file.webkitRelativePath;
      if (/\.lnk$/i.test(path)) { links++; continue; }
      if (!/\.xlsx?$/i.test(path) || path.split("/").some(part=>part.startsWith("~$") || part.startsWith(".") || part==="__MACOSX")) continue;
      if (file.size < 1 || file.size > limit || path.length > 1024 || /[\x00-\x1F]/.test(path)) { skipped++; continue; }
      if (seen.has(path.toLowerCase())) {
        report("Есть одинаковые пути с разным регистром. Выберите более узкую папку. Предыдущий каталог сохранён.");
        input.value=""; return;
      }
      seen.add(path.toLowerCase());
      files.set(path,file);
      list.push({path, size:file.size});
    }
    input.value="";
    if (!list.length && links) {
      report("В папке только ярлыки или нет доступных Excel. Ярлыков: "+links+". Откройте блок «Помощник Windows» ниже. Если вы уже выбрали каталог, он остался прежним.");
      return;
    }
    if (!list.length || list.length>25000 || new Blob([JSON.stringify(list)]).size>limit-100) {
      report(!list.length ? "Не нашлось доступных XLS или XLSX до 16 МБ. Проверьте папку." : "Каталог превышает 25 000 файлов или 16 МБ описаний. Выберите подраздел.");
      return;
    }
    const generation = crypto.randomUUID();
    state.files=files; state.generation=generation; state.request=null;
    report("Составляю список файлов…");
    setTriggerValue("event", {kind:"folder",generation,files:list,skipped,links});
  };
  if (state.generation && state.generation===data.generation) {
    button.textContent="Сменить или обновить папку";
    if (!data.request && !data.error) report("");
  } else if (data.generation && !state.generation) {
    report("Выберите папку повторно, чтобы открыть Excel из неё.");
  }
  const task = data.request;
  if (!task || task.id===state.request) return;
  state.request=task.id;
  const respond = payload=>{
    if (task.id===state.request) setTriggerValue("event", {kind:"book",id:task.id,generation:task.generation,path:task.path,...payload});
  };
  const file=state.files.get(task.path);
  if (!file || task.generation!==state.generation) {
    respond({error:true}); return;
  }
  report("Открываю выбранный Excel…");
  const reader = new FileReader();
  reader.onload = () => respond({content:reader.result.split(",")[1]});
  reader.onerror = reader.onabort = () => respond({error:true});
  reader.readAsDataURL(file);
}
