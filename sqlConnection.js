const sql = require("mssql");
const fs = require("fs");
const cron = require("node-cron");
const path = require("path");

const metaread = fs.readFileSync("./meta.json", "utf8");
const js = JSON.parse(metaread);

let pool = null;

const config = {
  server: js.server, // localhost
  database: js.db, // Igarashi
  driver: "mssql",
  user: js.login_name, // sa
  password: js.login_password, // x214
  options: {
    trustedConnection: false,
    trustServerCertificate: true,
  },
};

async function connectDB() {
  try {
    if (!pool) {
      pool = await sql.connect(config);
      console.log("✅ SQL Connected");
    }
    return pool;
  } catch (err) {
    console.error("❌ SQL Connection Error:", err);
    pool = null;
    return null;
  }
}

// wrapper → always returns connected SQL
function getsql() {
  return {
    query: async (q) => {
      const p = await connectDB();
      if (!p) throw new Error("❌ No SQL connection");
      return p.request().query(q);
    },
  };
}

async function find_table(table_name) {
  const sqlObj = getsql();
  const result = await sqlObj.query(`
    SELECT COUNT(*) as istable 
    FROM INFORMATION_SCHEMA.TABLES 
    WHERE TABLE_NAME = '${table_name}'
  `);
  return result.recordset[0].istable;
}

const gettable_name = async (params) => {
  const sqlObj = getsql();
  const result = await sqlObj.query(`SELECT TABLE_NAME 
FROM INFORMATION_SCHEMA.TABLES 
WHERE TABLE_TYPE = 'BASE TABLE';
`);

  return result?.recordset?.length
    ? result?.recordset?.filter(
        (item) =>
          item?.TABLE_NAME?.startsWith("DXP") ||
          item?.TABLE_NAME?.startsWith("MD") ||
          item?.TABLE_NAME?.startsWith("MES"),
      )
    : [];
};

async function deleteOldDatas() {
  try {
    const pool = await connectDB();
    if (!pool) return;

    console.log("⏳ Monthly cleanup started");

    const tablesToClean = await gettable_name();

    // Create backup root folder
    const backupRoot = path.join(__dirname, "backup");
    if (!fs.existsSync(backupRoot)) {
      fs.mkdirSync(backupRoot);
    }

    // Create date folder (YYYY-MM-DD)
    const today = new Date().toISOString().split("T")[0];
    const dateFolder = path.join(backupRoot, today);

    if (!fs.existsSync(dateFolder)) {
      fs.mkdirSync(dateFolder);
    }

    for (const table of tablesToClean) {
      const tableName = table.TABLE_NAME;
      console.log(`📦 Processing table: ${tableName}`);

      // Select old data (older than 6 months)
      const selectQuery = `
        SELECT * FROM ${tableName}
        WHERE Date_Time <= DATEADD(MONTH, -6, GETDATE())
      `;

      const result = await pool.request().query(selectQuery);
      const rows = result.recordset;

      if (!rows.length) {
        console.log(`⚪ No old data in ${tableName}`);
        continue;
      }

      let insertStatements = "";

      rows.forEach((row) => {
        const columns = Object.keys(row)
          .map((col) => `[${col}]`)
          .join(", ");

        const values = Object.values(row)
          .map((val) => {
            if (val === null) return "NULL";

            if (val instanceof Date) {
              return `'${val.toISOString()}'`;
            }

            return `'${String(val).replace(/'/g, "''")}'`;
          })
          .join(", ");

        insertStatements += `INSERT INTO ${tableName} (${columns}) VALUES (${values});\n`;
      });

      // File name
      const fileName = `${tableName}_backup_${Date.now()}.sql`;
      const filePath = path.join(dateFolder, fileName);

      // Write backup file
      fs.writeFileSync(filePath, insertStatements, "utf8");

      console.log(`✅ Backup created: ${fileName}`);

      // Delete exported records
      const deleteQuery = `
        DELETE FROM ${tableName}
        WHERE Date_Time <= DATEADD(MONTH, -6, GETDATE())
      `;

      const deleteResult = await pool.request().query(deleteQuery);

      console.log(
        `🗑 Deleted ${deleteResult.rowsAffected[0]} rows from ${tableName}`,
      );
    }

    console.log("✅ Monthly cleanup completed successfully");
  } catch (err) {
    console.error("❌ Cleanup failed:", err);
  }
}

cron.schedule(
  "0 10 1 * *",
  async () => {
    console.log("📅 Scheduled Monthly Cleanup Running...");
    await deleteOldDatas();
  },
  {
    timezone: "Asia/Kolkata",
  },
);

module.exports = { getsql, connectDB, find_table };
