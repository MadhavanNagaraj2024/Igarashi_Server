const { app, BrowserWindow, ipcMain, shell } = require("electron/main");
const path = require("path");
const fs = require("fs");

const { spawn } = require("child_process");
const {
  getdata,
  createExcel_concurrent,
  gettable_name,
  gettable_structure,
  add_template,
  get_excel_template,
  adduser,
  getusers,
  deleteuser,
  updateuser,
  checkexistuser,
  userlogin,
  tablerename,
  gettablename,
  checkexisttable,
  getactivetable,
  checkexisttemplate,
  deletetemplate,
  editedTemplates,
  getdmcdata,
} = require("./api");
// const frnt=spawn("npx vite preview")
const metaread = fs.readFileSync("./meta.json", { encoding: "utf8" });
const js = JSON.parse(metaread);
require("./sqlConnection.js");
const frnt = spawn(
  "npx",
  ["vite", "preview", "--port", "4181", "--strictPort"],
  {
    // detached: true, // Runs independently of the parent process
    // stdio: 'ignore'
    shell: true,
  },
);
// const frnt=exec("npx vite preview --port 4181")
frnt.stdout.on("data", (data) => {
  console.log(`stdout: ${data}`);
});

frnt.stderr.on("data", (data) => {
  console.error(`stderr: ${data}`);
});
// frnt.unref();
frnt.on("close", (code) => {
  console.log(`Process exited with code ${code}`);
});

const createWindow = () => {
  // Create the browser window.
  const mainWindow = new BrowserWindow({
    width: 800,
    height: 600,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      nodeIntegration: false, // Disable unless needed
      contextIsolation: true,
      // offscreen: true,
    },
  });

  // and load the index.html of the app.
  // mainWindow.loadFile('./html/index(1).html')
  mainWindow.loadURL(`http://localhost:${js.port}/`);
  // mainWindow.loadFile(path.join(__dirname, "dist", "index.html"))
  // Open the DevTools.
  // mainWindow.webContents.openDevTools()
  // mainWindow.webContents.openDevTools();
};

// This method will be called when Electron has finished
// initialization and is ready to create browser windows.
// Some APIs can only be used after this event occurs.

app.whenReady().then(() => {
  ipcMain.handle("ping", async (event, data) => {
    return await createExcel_concurrent(data);
  });

  ipcMain.handle("openfolder", (event, data) => {
    const { exec } = require("child_process");
    // const folderPath = 'C:\\path\\to\\your\\folder';

    exec(`start "" "${data}"`, (err) => {
      if (err) {
        console.error("Error opening folder:", err);
      } else {
        // console.log('Folder opened successfully.');
      }
    });
  });
  ipcMain.handle("metadata", async (event, data) => {
    const jsonfs = require("fs").promises;
    const metaread = await jsonfs.readFile("./meta.json", "utf8");
    const metadata = JSON.parse(metaread);
    return metadata ? metadata : {};
  });
  ipcMain.handle("metadata_write", async (event, data) => {
    try {
      const jsondata = JSON.stringify(data, null, 2);
      const jsonfs = require("fs").promises;

      await jsonfs.writeFile("./meta.json", jsondata, "utf8");
      app.exit(0);
      app.relaunch();

      return "success";
    } catch (error) {
      return "fail";
    }
  });
  ipcMain.handle("getdata", async (event, data) => {
    const result = await getdata(data);
    return result;
  });

  ipcMain.handle("gettable_name", async (event, data) => {
    const result = await gettable_name(data);

    return result;
  });

  ipcMain.handle("checkexistuser", async (event, data) => {
    const res = await checkexistuser(data);
    return res;
  });

  ipcMain.handle("checkexisttable", async (event, data) => {
    const res = await checkexisttable(data);
    return res;
  });

  ipcMain.handle("userlogin", async (event, data) => {
    const res = await userlogin(data);
    return res;
  });

  ipcMain.handle("test1", () => {
    return "api call";
  });

  ipcMain.handle("excelTemplate", async (event, data) => {
    const template = await add_template(data);
    return template;
  });

  ipcMain.handle("get_excel_template", async (event, data) => {
    const result = await get_excel_template(data);
    return result;
  });

  ipcMain.handle("gettable_structure", async (event, data) => {
    const result = await gettable_structure(data);

    return result;
  });

  ipcMain.handle("adduser", async (event, data) => {
    const res = await adduser(data);
    return res;
  });

  ipcMain.handle("getusers", async (event) => {
    const res = await getusers();
    return res;
  });

  ipcMain.handle("deleteuser", async (event, data) => {
    const res = await deleteuser(data);
    return res;
  });

  ipcMain.handle("updateuser", async (event, data) => {
    const res = await updateuser(data);
    return res;
  });

  ipcMain.handle("tablerename", async (event, data) => {
    const res = await tablerename(data);
    return res;
  });

  ipcMain.handle("gettablename", async (event, data) => {
    const res = await gettablename();
    return res;
  });

  ipcMain.handle("getactivetable", async (event) => {
    const res = await getactivetable();
    return res;
  });

  ipcMain.handle("checkexisttemplate", async (event, data) => {
    const res = await checkexisttemplate(data);
    return res;
  });

  ipcMain.handle("editedTemplates", async (event, data) => {
    const res = await editedTemplates(data);
    return res;
  });

  ipcMain.handle("deletetemplate", async (event, data) => {
    const res = await deletetemplate(data);
    return res;
  });

  ipcMain.handle("getdmcdata", async (event, data) => {
    const res = await getdmcdata(data);
    return res;
  });

  ipcMain.handle(
    "save-traceability-excel",
    async (event, { buffer, fileName }) => {
      try {
        // 🔹 Application Base Folder
        const basePath = app.getAppPath();

        const traceFolder = path.join(basePath, "Traceability");
        const today = new Date().toISOString().split("T")[0];
        const todayFolder = path.join(traceFolder, today);

        // Create folder recursively
        fs.mkdirSync(todayFolder, { recursive: true });

        const filePath = path.join(todayFolder, fileName);

        fs.writeFileSync(filePath, buffer);

        console.log("Saved at:", filePath);

        return { success: true, path: filePath };
      } catch (error) {
        console.error("Save Error:", error);
        return { success: false };
      }
    },
  );

  ipcMain.handle("open-traceability-folder", async () => {
    try {
      const basePath = process.cwd();

      const today = new Date().toISOString().split("T")[0];
      const folderPath = path.join(basePath, "Traceability", today);

      if (!fs.existsSync(folderPath)) {
        return { success: false };
      }

      await shell.openPath(folderPath);

      return { success: true };
    } catch (error) {
      console.error(error);
      return { success: false };
    }
  });

  createWindow();

  app.on("activate", () => {
    // On macOS it's common to re-create a window in the app when the
    // dock icon is clicked and there are no other windows open.
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

// Quit when all windows are closed, except on macOS. There, it's common
// for applications and their menu bar to stay active until the user quits
// explicitly with Cmd + Q.
app.on("before-quit", () => {
  console.log("Closing app, killing background process...");
  if (frnt) {
    frnt.kill(); // Ensure child process is killed
  }
});
app.on("window-all-closed", () => {
  console.log("closeddddd");
  // frnt.kill("SIGTERM");
  if (process.platform !== "darwin") app.quit();
  process.exit();
});

// In this file you can include the rest of your app's specific main process
// code. You can also put them in separate files and require them here.
// Step 1: Create a transporter object
