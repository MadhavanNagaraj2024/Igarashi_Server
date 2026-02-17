const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("versions", {
  node: () => process.versions.node,
  chrome: () => process.versions.chrome,
  electron: () => process.versions.electron,
  ping: (data) => ipcRenderer.invoke("ping", data),
  openfolder: (data) => ipcRenderer.invoke("openfolder", data),
  metadata: (data) => ipcRenderer.invoke("metadata", data),
  metadata_write: (data) => ipcRenderer.invoke("metadata_write", data),
  getdata: (data) => ipcRenderer.invoke("getdata", data),
  gettable_name: (data) => ipcRenderer.invoke("gettable_name", data),
  gettable_structure: (data) => ipcRenderer.invoke("gettable_structure", data),
  tets1: (data) => ipcRenderer.invoke("test1", data),
  excel_template: (data) => ipcRenderer.invoke("excelTemplate", data),
  get_excel_template: (data) => ipcRenderer.invoke("get_excel_template", data),
  adduser: (data) => ipcRenderer.invoke("adduser", data),
  getusers: (data) => ipcRenderer.invoke("getusers", data),
  updateuser: (data) => ipcRenderer.invoke("updateuser", data),
  deleteuser: (data) => ipcRenderer.invoke("deleteuser", data),
  checkexistuser: (data) => ipcRenderer.invoke("checkexistuser", data),
  userlogin: (data) => ipcRenderer.invoke("userlogin", data),
  tablerename: (data) => ipcRenderer.invoke("tablerename", data),
  gettablename: (data) => ipcRenderer.invoke("gettablename", data),
  checkexisttable: (data) => ipcRenderer.invoke("checkexisttable", data),
  getactivetable: (data) => ipcRenderer.invoke("getactivetable", data),
  checkexisttemplate: (data) => ipcRenderer.invoke("checkexisttemplate", data),
  editedTemplates: (data) => ipcRenderer.invoke("editedTemplates", data),
  deletetemplate: (data) => ipcRenderer.invoke("deletetemplate", data),
  getdmcdata: (data) => ipcRenderer.invoke("getdmcdata", data),
  saveTraceabilityExcel: (data) =>
    ipcRenderer.invoke("save-traceability-excel", data),
  openTraceabilityFolder: () => ipcRenderer.invoke("open-traceability-folder"),
});

console.log("preload loaded");
