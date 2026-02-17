const XLSX = require("xlsx-js-style");
const path = require("path");
const fs = require("fs");
const sql = require("./sqlConnection.js").getsql();

// const nodemailer = require('nodemailer');
const { Worker } = require("worker_threads");
// const js=require("./meta.json")
// main.js
// const Piscina = require("piscina");
// Modules to control application life and create native browser window

const metaread = fs.readFileSync("./meta.json", { encoding: "utf8" });
const js = JSON.parse(metaread);

const config =
  js.login_name && js.login_password
    ? {
        // SQL Server Authentication
        server: js.server,
        database: js.db,
        user: js.login_name,
        password: js.login_password,
        options: {
          trustedConnection: false, // Must be false for SQL auth
          trustServerCertificate: true, // Set to true to avoid certificate issues
          enableArithAbort: true,
        },
        driver: "mssql",
      }
    : {
        // Windows Authentication
        server: js.server,
        database: js.db,
        options: {
          trustedConnection: true, // Must be true for Windows auth
          trustServerCertificate: true, // Set to true
          enableArithAbort: true,
        },
        driver: "mssql",
      };

function trimDecimal(value, dp) {
  if (value == null || value === "") return value;

  const str = value.toString();
  if (!str.includes(".")) return str;

  const [intPart, decPart] = str.split(".");
  const trimmed = decPart.slice(0, dp);

  return trimmed.length ? `${intPart}.${trimmed}` : intPart;
}

const getdata = async (data) => {
  const c_shift = `(DATEPART(HOUR, ${js.date_field}) >= ${
    data.from_time?.split(":")?.[0]
  } AND DATEPART(HOUR, ${js.date_field}) < 24) OR (DATEPART(HOUR, ${
    js.date_field
  }) >= 0 AND DATEPART(HOUR, ${js.date_field}) < ${
    data.to_time?.split(":")?.[0]
  })`;
  const All_shift = ` DATEPART(HOUR, ${js.date_field}) >= ${
    data.from_time?.split(":")[0]
  }   AND DATEPART(HOUR, ${js.date_field}) <  ${
    data?.to_time?.split(":")[0]
  }   AND DATEPART(MINUTE, ${js.date_field}) >= 0   AND DATEPART(MINUTE, ${
    js.date_field
  }) <= 59`;

  const query = `
SELECT *
FROM ${data.machine}
WHERE ${js.date_field} >= '${data?.fromDate}T00:00:00.000' AND ${
    js.date_field
  } <= '${data?.toDate}T23:59:59.000'
AND CAST(${js.date_field} AS TIME) BETWEEN '${data.from_time}:00' AND '${
    data.to_time
  }:00'
 ORDER BY Date_Time ASC OFFSET ${
   data?.pageIndex * data?.pageSize
 } ROWS FETCH NEXT ${data?.pageSize} ROWS ONLY;;
`;
  const result = await sql.query(query);

  const query_length = `
SELECT COUNT(*) AS total
FROM ${data.machine}
WHERE ${js.date_field} >= '${data?.fromDate}T00:00:00.000' AND ${js.date_field} <= '${data?.toDate}T23:59:59.000'
AND CAST(${js.date_field} AS TIME) BETWEEN '${data.from_time}:00' AND '${data.to_time}:00'
`;

  const result_length = await sql.query(query_length);

  let formattedData = result.recordset;

  try {
    const get_template = await sql.query(`
      SELECT *
      FROM excel_template 
      WHERE tablename = '${data.machine}' 
        AND template_name = '${data.getSelTemplate}'
        AND status = 1
        AND display = 1
    `);

    const templateMap = {};
    get_template.recordset.forEach((t) => {
      templateMap[t.field] = t;
    });

    console.log("templateMap", templateMap);

    // APPLY DECIMAL TRIM
    formattedData = result.recordset.map((row) => {
      const newRow = { ...row };

      for (const field in templateMap) {
        const temp = templateMap[field];

        if (temp.DATA_TYPE === "float" || temp.DATA_TYPE === "decimal") {
          const dp = temp.decimalpoint ?? 3;
          newRow[field] = trimDecimal(newRow[field], dp);
        }
      }

      return newRow;
    });
  } catch (error) {
    console.log("error in fixing decimal trimming", error);
  }

  console.log("formattedData", formattedData);

  return {
    data: formattedData,
    data_length: result_length.recordset[0].total,
  };
};

const folderPath = `./Backup/${
  new Date().toISOString().split("T")[0]
}/DOWNLOAD`;

if (!fs.existsSync(folderPath)) {
  fs.mkdirSync(folderPath, { recursive: true }, (err) => {
    console.log(err);
  });
} else {
  // console.log("already exits");
}

const createExcel = async (data) => {
  const backup_name = folderPath + "/DOWNLOAD";

  const mainvoid = async () => {
    const c_shift = `(DATEPART(HOUR, ${js.date_field}) >= ${
      data.from_time?.split(":")?.[0]
    } AND DATEPART(HOUR, ${js.date_field}) < 24) OR (DATEPART(HOUR, ${
      js.date_field
    }) >= 0 AND DATEPART(HOUR, ${js.date_field}) < ${
      data.to_time?.split(":")?.[0]
    })`;
    const All_shift = ` DATEPART(HOUR, ${js.date_field}) >= ${
      data.from_time?.split(":")[0]
    }   AND DATEPART(HOUR, ${js.date_field}) <  ${
      data?.to_time?.split(":")[0]
    }   AND DATEPART(MINUTE, ${js.date_field}) >= 0   AND DATEPART(MINUTE, ${
      js.date_field
    }) <= 59;`;
    const result = await sql.query(
      `SELECT * FROM ${data.machine} WHERE ${js.date_field} >= '${
        data?.fromDate
      }' AND ${js.date_field} <= '${data?.toDate}' AND ${
        parseInt(data.from_time?.split(":")?.[0]) <
        parseInt(data?.to_time?.split(":")?.[0])
          ? All_shift
          : c_shift
      } `,
    );
    if (result?.recordset) {
      const headers = Object.keys(result.recordset[0]);

      const header_data = [
        "",
        "",
        "DECELERATION",
        "",
        "",
        "TERMINAL RESISTANCE",
        "",
        "",
        "NO LOAD VOLTAGE",
        "",
        "",
        "NO LOAD CURRENT",
        "",
        "",
        "NO LOAD SPEED",
        "",
        "",
        "LOAD VOLTAGE",
        "",
        "",
        "LOAD CURRENT",
        "",
        "",
        "LOAD SPEED",
      ];

      const ws = XLSX.utils.aoa_to_sheet([
        header_data,
        headers,
        ...result.recordset?.reduce((prv, cur) => {
          prv.push(headers.map((item) => cur[item] || ""));
          return prv;
        }, []),
      ]);
      const wb = XLSX.utils.book_new();

      const headerColor1 = ["#366092"];
      const headerColor2 = ["366092", "92CDDC"];
      const headerkeys = {
        Shift: "f2f2f2",
        Date_Time: "508ed9",
        Motor_No: "92cddd",
        Min: "ffff67",
        Max: "fbbe8f",
        "Actual CW": "f2f2f2",
        "Actual CCW": "f2f2f2",
        Actual: "f2f2f2",
        "RPM Variation": "f2f2f2",
        "Hall Sensor": "f2f2f2",
        "DOR Result": "f2f2f2",
        "TIR Result": "f2f2f2",
      };
      const headerColors = [
        "f2f2f2",
        "508ed9",
        "92cddd",
        "ffff67",
        "fbbe8f",
        "f2f2f2",
        "f2f2f2",
        "FFD700",
        "FFDAB9",
        "FF8C00",
        "CC5500",
        "FF0000",
        "DC143C",
        "FFFACD",
        "FFD700",
        "FFDAB9",
        "FF8C00",
        "CC5500",
        "FF0000",
        "DC143C",
      ];

      header_data.forEach((header, index) => {
        const cell0 = XLSX.utils.encode_cell({ r: 0, c: index });

        if (!ws[cell0]) ws[cell0] = {}; // Ensure the cell exists

        ws[cell0].s = {
          font: { bold: true, color: { rgb: "E9E9E9" } }, // Light gray text
          fill: {
            patternType: "solid", // Required for background color
            fgColor: { rgb: headerColor2[0] }, // Alternate colors
          },
        };
      });
      for (let index = 1; index <= result.recordset.length; index++) {
        // const element = result.recordset[index];

        headers.forEach((header, hindex) => {
          if (index === 1) {
            const cell1 = XLSX.utils.encode_cell({ r: index, c: hindex });

            if (!ws[cell1]) ws[cell1] = {}; // Ensure the cell exists

            ws[cell1].s = {
              font: { bold: true, color: { rgb: "E9E9E9" } }, // Light gray text
              fill: {
                patternType: "solid", // Required for background color
                fgColor: { rgb: headerColor2[0] }, // Alternate colors
              },
            };
          } else {
            const cell0 = XLSX.utils.encode_cell({ r: index, c: hindex });

            if (!ws[cell0]) ws[cell0] = {}; // Ensure the cell exists

            ws[cell0].s = {
              font: { bold: true, color: { rgb: "000000" } }, // Light gray text
              fill: {
                patternType: "solid", // Required for background color
                fgColor: { rgb: headerkeys[header] || "E9E9E9" }, // Alternate colors
              },
            };
          }
        });
      }
      XLSX.utils.book_append_sheet(wb, ws, `mssql`);

      const filepath = path.join(
        __dirname,
        "../",
        "../",
        backup_name +
          `/${data?.fromDate}__${data?.toDate}_${new Date()
            .toTimeString()
            .slice(0, 9)
            .split(":")
            .join("_")}.xlsx`,
      );

      XLSX.writeFile(wb, filepath);
      return path.join(__dirname, "../", "../", backup_name);
    } else {
    }
  };
  if (!fs.existsSync(backup_name)) {
    fs.mkdirSync(backup_name, { recursive: true });

    return await mainvoid();
  } else {
    return await mainvoid();
  }
};
//  const worker = new Worker("./worker/excel_worker.js");
// const pool = new Piscina({
//   filename: path.resolve(__dirname, "worker","excel_worker.js"),
//   maxThreads: 4, // Adjust based on CPU cores
// });

const createExcel_concurrent = async (data) => {
  const c_shift = `(DATEPART(HOUR, ${
    js.date_field
  }) >= ${+data.from_time?.split(":")?.[0]} AND DATEPART(HOUR, ${
    js.date_field
  }) < 24) OR (DATEPART(HOUR, ${js.date_field}) >= 0 AND DATEPART(HOUR, ${
    js.date_field
  }) < ${+data.to_time?.split(":")?.[0]})`;
  const All_shift = ` DATEPART(HOUR, ${
    js.date_field
  }) >= ${+data.from_time?.split(":")[0]}   AND DATEPART(HOUR, ${
    js.date_field
  }) <  ${+data?.to_time?.split(":")[0]}   AND DATEPART(MINUTE, ${
    js.date_field
  }) >= 0   AND DATEPART(MINUTE, ${js.date_field}) <= 59;`;

  const query = `
  SELECT *
  FROM ${data.machine}
  WHERE ${js.date_field} >= '${data?.fromDate}T00:00:00.000' AND ${js.date_field} <= '${data?.toDate}T23:59:59.000'
  AND CAST(${js.date_field} AS TIME) BETWEEN '${data.from_time}:00' AND '${data.to_time}:00'
  ORDER BY ${js.date_field} ASC;
`;
  const result = await sql.query(query);

  let formattedData = result.recordset;

  try {
    const get_template = await sql.query(`
      SELECT *
      FROM excel_template 
      WHERE tablename = '${data.machine}' 
        AND template_name = '${data.getSelTemplate}'
        AND status = 1
        AND display = 1
    `);

    const templateMap = {};
    get_template.recordset.forEach((t) => {
      templateMap[t.field] = t;
    });

    // APPLY DECIMAL TRIM
    formattedData = result.recordset.map((row) => {
      const newRow = { ...row };

      for (const field in templateMap) {
        const temp = templateMap[field];

        if (temp.DATA_TYPE === "float" || temp.DATA_TYPE === "decimal") {
          const dp = temp.decimalpoint ?? 3;
          newRow[field] = trimDecimal(newRow[field], dp);
        }
      }

      return newRow;
    });
  } catch (error) {
    console.log("error in fixing decimal trimming", error);
  }

  console.log("formattedData", formattedData);

  console.log(
    "result",
    formattedData?.map((d) => d.Terminal_Height_Positive_INFAC),
  );

  try {
    const ress = await sql.query(
      `SELECT * from excel_template where tablename = '${data?.machine}' AND template_name = '${data?.getSelTemplate}' AND status = 1 AND display = 1`,
    );

    let sqlData = ress?.recordset || [];

    console.log("sqlData", sqlData);

    // FORMAT INTO HEADERS ARRAY
    const headers = sqlData.map((item) => ({
      oldHeader: item.field,
      newHeader: item.header,
      header_bg: item.header_bg || "#ffffff",
      header_text: item.header_text || "#000000",
      content_bg: item.content_bg || "#ffffff",
      content_text: item.content_text || "#000000",
      order_no: item?.order_no ?? 9999,
      display: item.display ?? 0,
      DATA_TYPE: item.DATA_TYPE ?? "",
      type: item.type || "DATE",
    }));

    if (sqlData.length) {
      data.finalColumns = headers;
    }
  } catch (error) {
    console.log("error fetching in final header", error);
  }

  return await new Promise((resolve, reject) => {
    const worker = new Worker("./worker/excel_worker.js");

    worker.on("message", (message) => {
      resolve(message);
    });

    worker.on("error", (message) => {
      resolve(message.message);
    });

    if (formattedData?.length) {
      worker.postMessage({ result: formattedData, data });
    } else {
      resolve("no data to export");
    }
  });
};

const gettable_name = async (params) => {
  const result = await sql.query(`SELECT TABLE_NAME 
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

const gettable_structure = async (params) => {
  const result = await sql.query(`SELECT COLUMN_NAME, DATA_TYPE 
FROM INFORMATION_SCHEMA.COLUMNS 
WHERE TABLE_NAME = '${params?.TABLE_NAME}';`);

  return result?.recordset?.length ? result?.recordset : [];
};

const add_template = async (data) => {
  const { tableName, template, templateName } = data;

  var qResult;

  for (const row of template) {
    qResult = await sql.query(`
      IF EXISTS ( 
        SELECT 1 FROM excel_template 
        WHERE tablename = '${tableName}' 
        AND field = '${row.oldHeader}' 
        AND template_name = '${templateName}'
      )
      BEGIN
        UPDATE excel_template
        SET header = '${row.newHeader}', 
            header_bg = '${row.header_bg}',
            header_text = '${row.header_text}',
            content_bg = '${row.content_bg}',
            content_text = '${row.content_text}',
            order_no = '${row?.order_no}',
            display = '${row.display}',
            DATA_TYPE = '${row?.DATA_TYPE}',
            decimalpoint = '${row?.decimalpoint}',
            roundof = '${row?.roundof ?? 0}',
            template_name = '${templateName}',
            updated_at = GETDATE()
        WHERE tablename = '${tableName}'
        AND field = '${row.oldHeader}'
        AND template_name = '${templateName}';
      END
      ELSE
      BEGIN
        INSERT INTO excel_template (tablename, field, header, header_bg, header_text, content_bg , content_text , display , DATA_TYPE, decimalpoint , template_name ,created_at , order_no , roundof , status)
        VALUES (
          '${tableName}',
          '${row.oldHeader}',
          '${row.newHeader}',
          '${row.header_bg}',
          '${row.header_text}',
          '${row.content_bg}',
          '${row.content_text}',
          '${row.display}',
          '${row?.DATA_TYPE}',
          '${row?.decimalpoint}',
          '${templateName}',
          GETDATE(),
          '${row?.order_no}',
          '${row?.roundof}',
          1
        );
      END
    `);
  }

  return { message: "Inserted/Updated successfully" };
};

const get_excel_template = async (data) => {
  const { tableName, template } = data;

  const result = await sql.query(`
    SELECT field AS oldHeader,
           header AS newHeader,
           header_bg,
           header_text,
           content_bg,
           content_text,
           order_no,
           display,
           decimalpoint,
           DATA_TYPE,
           roundof,
           template_name
    FROM excel_template
    WHERE tablename = '${tableName}' AND template_name ='${template}' AND display = 1 AND status = 1
  `);

  return result.recordset;
};

const adduser = async (data) => {
  const { fullname, username, password, page } = data;

  const result =
    await sql.query(`INSERT INTO users (fullname, username, password, page, status, created_at )
        VALUES (
          '${fullname}',
          '${username}',
          '${password}',
          '${page}',
          1,
          GETDATE()
        )`);

  if (result?.rowsAffected?.length) {
    return "User Added Successfully";
  }
};

const getusers = async () => {
  const result = await sql.query(`SELECT * FROM users where status = 1`);
  return result;
};

const deleteuser = async (querystr) => {
  try {
    const result = await sql.query(querystr);

    if (result.rowsAffected[0] === 0) {
      return { message: "No user found", success: false };
    }

    return { message: "User deleted successfully", success: true };
  } catch (error) {
    console.error("Error deleting user:", error);
    throw error;
  }
};

const updateuser = async (querystr) => {
  try {
    const result = await sql.query(querystr);

    if (result?.rowsAffected?.length) {
      return { message: "User Updated Successfully" };
    }
  } catch (error) {
    console.log("Error in Update user", error);
  }
};

const checkexistuser = async (data) => {
  try {
    const res = await sql.query(
      `SELECT * FROM users WHERE username = '${data?.trim()}' and status = 1`,
    );

    if (res?.recordset?.length) {
      return "Exists";
    } else {
      return "New Data";
    }
  } catch (error) {
    console.log("Error Fetching in Check users", error);
  }
};

const userlogin = async (data) => {
  const user = await sql.query(
    `SELECT * FROM users where username = '${data?.username}' and password = '${data?.password}' and status = 1`,
  );

  if (data?.username === user?.recordset[0]?.username) {
    return {
      username: user?.recordset[0]?.username,
      page: user?.recordset[0]?.page,
      status: true,
    };
  } else {
    return { user: "", status: false };
  }
};

const tablerename = async (data) => {
  try {
    if (data?.getType === "Insert") {
      const insertResult =
        await sql.query(`INSERT INTO export_tables (machinename, exportname, created_at, updated_at , status)
          VALUES (
            '${data?.getOldName}',
            '${data?.getNewName}',
            GETDATE(),
            GETDATE(),
            1
          )`);
      if (insertResult?.rowsAffected?.length) {
        return { message: "Table Name Successfully" };
      }
    }

    if (data?.getType === "Update") {
      const updateResult = await sql.query(`
        UPDATE export_tables
        SET machinename = '${data?.getOldName}',
            exportname = '${data?.getNewName}',
            updated_at = GETDATE()
        WHERE machinename = '${data?.getOldName}'
      `);

      if (updateResult?.rowsAffected?.length) {
        return { message: "Table Name Successfully" };
      }
    }

    if (data?.getType === "Visiblity") {
      const visibleResult = await sql.query(`
        UPDATE export_tables
        SET status = ${data?.status},
            updated_at = GETDATE()
        WHERE machinename = '${data?.getOldName}'
      `);

      if (visibleResult?.rowsAffected?.length) {
        return {
          status: data?.status,
          message: "Table Name Successfully",
        };
      }
    }
  } catch (error) {
    console.log("Error in Table Rename", error);
  }
};

const gettablename = async () => {
  const allTables = await gettable_name();

  const tableNames = allTables.map((t) => `'${t?.TABLE_NAME}'`)?.join(",");

  const reNameTablesRes = await sql.query(
    `SELECT * FROM export_tables WHERE machinename IN (${tableNames})`,
  );
  const reNameTables = reNameTablesRes?.recordset;

  const mergedArray = allTables?.map((table) => {
    const match = reNameTables?.find((x) => x.machinename === table.TABLE_NAME);

    return {
      TABLE_NAME: table?.TABLE_NAME,
      exportname: match?.exportname ?? "",
      status: match?.status ?? 0,
    };
  });

  return { mergedArray };
};

const checkexisttable = async (data) => {
  try {
    const res = await sql.query(
      `SELECT * FROM export_tables WHERE exportname = '${data?.trim()}'`,
    );

    if (res?.recordset?.length) {
      return "Exists";
    } else {
      return "New Data";
    }
  } catch (error) {
    console.log("Error Fetching in Check users", error);
  }
};

const getactivetable = async () => {
  try {
    const getActiveData = await sql.query(
      `SELECT * FROM export_tables where status = 1`,
    );

    return getActiveData?.recordset?.length
      ? getActiveData?.recordset?.map((item) => ({
          TABLE_NAME: item?.exportname,
          machinename: item?.machinename,
        }))
      : [];
  } catch (error) {
    console.log("Error in getting active tables");
  }
};

const checkexisttemplate = async (data) => {
  const { tableName, templateName } = data;

  try {
    const res = await sql.query(
      `SELECT * FROM excel_template WHERE tablename = '${tableName?.trim()}' AND template_name = '${templateName?.trim()}' AND status = 1`,
    );

    if (res?.recordset?.length) {
      return "Exists";
    } else {
      return "New Data";
    }
  } catch (error) {
    console.log("Error Fetching in Check users", error);
  }
};

const editedTemplates = async (data) => {
  try {
    const res = await sql.query(
      `SELECT DISTINCT template_name 
       FROM excel_template 
       WHERE tablename = '${data?.trim()}' AND status = 1
       GROUP BY template_name`,
    );

    return res.recordset;
  } catch (error) {
    console.log("Error FEtching in Edited Templates", error);
  }
};

const deletetemplate = async (data) => {
  const { machine, getSelTemplate } = data;

  try {
    const res = await sql.query(`
      UPDATE excel_template
      SET status = 0
      WHERE tablename = '${machine}' 
        AND template_name = '${getSelTemplate}'
    `);

    return res;
  } catch (error) {
    console.log("Error in Delete Template :", error);
  }
};

const getdmcdata = async (data) => {
  const { getDmc } = data;

  try {
    const activeTablesRes = await getactivetable();
    console.log("activeTablesRes", activeTablesRes);

    let resultDataz = [];

    for (const table of activeTablesRes) {
      const result = await sql.query(
        `SELECT * FROM ${table?.machinename} WHERE LTRIM(RTRIM(DMC_Data)) = '${getDmc}'`,
      );

      resultDataz.push({
        machinename : table?.machinename,
        table: table?.TABLE_NAME,
        data: result?.recordset || [],
      });
    }

    console.log("DMCCode", getDmc);

    return resultDataz;
  } catch (error) {
    console.log("Error in fetching DMC data", error);
  }
};



//localhost:5173/settings

http: module.exports = {
  getdata,
  createExcel,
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
  editedTemplates,
  deletetemplate,
  getdmcdata,
};
