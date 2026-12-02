/* Сверка выполняется внутри браузера, на виртуальном диске отдельного Worker. */
async function bytes(url) {
  const response = await fetch(url);
  if (!response.ok) throw new Error("Не удалось загрузить компонент " + url);
  return new Uint8Array(await response.arrayBuffer());
}
async function initialize() {
  const indexURL = new URL("vendor/pyodide/", self.location.href).href;
  importScripts(indexURL + "pyodide.js");
  const py = await loadPyodide({indexURL});
  const files = await Promise.all(["skill.zip", "vendor/pyodide/openpyxl.whl", "vendor/pyodide/et_xmlfile.whl"].map(bytes));
  for (const [i, file] of files.entries()) py.unpackArchive(file, "zip", {extractDir: i ? "/lib/audit" : "/skill"});
  py.runPython("import sys, json, shutil\nfrom pathlib import Path\nsys.path[:0] = ['/skill/scripts','/lib/audit']\nfrom reconcile import run");
  return py;
}
const runtime = initialize();
self.onmessage = async ({data}) => {
  try {
    const py = await runtime;
    py.runPython("shutil.rmtree('/batch', ignore_errors=True)\nPath('/batch').mkdir()");
    const entries = [];
    for (const [i, file] of data.entries()) {
      // Каждое вложение лежит в своём каталоге, даже при одинаковых отображаемых именах.
      const leaf = file.name.split(/[\\/]/).pop();
      if (!leaf || !leaf.toLowerCase().endsWith(".xlsx")) throw new Error("Нужны три книги XLSX.");
      const folder = "/batch/" + i;
      py.FS.mkdir(folder);
      py.FS.writeFile(folder + "/" + leaf, new Uint8Array(file.body));
      entries.push(folder + "/" + leaf);
    }
    py.globals.set("audit_paths", JSON.stringify(entries));
    const dataOut = JSON.parse(py.runPython("json.dumps(run([Path(p) for p in json.loads(audit_paths)], Path('/batch/report')), ensure_ascii=False)"));
    const excel = py.FS.readFile(dataOut.file).slice();
    self.postMessage({summary:dataOut, excel:excel.buffer}, [excel.buffer]);
  } catch (error) {
    const lines = String(error.message).trim().split("\n");
    self.postMessage({error:lines[lines.length-1].replace(/^(ValueError|OSError|BadZipFile):\s*/, "")});
  }
};
