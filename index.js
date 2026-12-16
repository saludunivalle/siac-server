const express = require("express");
const { google } = require("googleapis");
const bodyParser = require("body-parser");
const cors = require("cors");
const path = require("path");
const stream = require("stream");
const multer = require("multer");
const fs = require("fs");
const { sheetValuesToObject } = require("./utils");
const { config } = require("dotenv");
const cookieParser = require("cookie-parser");
config();

const app = express();
const router = express.Router();
const PORT = process.env.PORT || 3001;

// Configuración de multer para almacenamiento en memoria
const upload = multer({ storage: multer.memoryStorage() });

// ID de la carpeta principal en Google Drive
const parentFolderId = "178MjHfhOhkZCs4mOAtXdJ8EjDW08PEoC";

let jwtClient = new google.auth.JWT(
  process.env.client_email,
  null,
  process.env.private_key.replace(/\\n/g, "\n"),
  [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
  ],
);

jwtClient.authorize((err) => {
  if (err) {
    console.log("Error connecting to Google APIs:", err);
  } else {
    console.log("Successfully connected to Google APIs!");
  }
});

// Inicializar el cliente de la API de Google Drive
const drive = google.drive({ version: "v3", auth: jwtClient });

app.use(bodyParser.json());
app.use(cors());
app.use(cookieParser());

// Middleware para establecer cookies SameSite y secure
app.use((req, res, next) => {
  res.cookie("exampleCookie", "cookieValue", {
    sameSite: "None",
    secure: true,
    httpOnly: true,
  });
  next();
});

//Función para obtener el rango de las hojas de cálculo
const getSheetRange = (sheetName) => {
  const ranges = {
    Programas: "PROGRAMAS!A1:BC5000",
    Seguimientos: "SEGUIMIENTOS!A1:N10000",
    Permisos: "PERMISOS!A1:E1000",
    Proc_X_Doc: "PROC_X_PROG_DOCS!A1:E5000",
    Proc_Fases: "PROC_FASES!A1:F1000",
    Proc_Fases_Sup: "PROC_FASES!Q:S1000",
    Proc_X_Prog: "PROC_X_PROG!A1:C5000",
    Proc_Fases_Doc: "PROC_FASES!I1:L1000",
    Act_x_Prog_Est: "ACT_X_PROG_ESTADOS!A1:D1000",
    Asig_X_Prog: "ASIG_X_PROG!A1:D1000",
    ASIGNATURAS: "ASIGNATURAS!A1:K1000",
    PRACTICAS: "PRACTICAS!A1:K1000",
    PRACTICA_ESCENARIO: "PRACTICA_ESCENARIO!A1:S1000",
    PRACTICA_ESCENARIO_GRUPO: "PRACTICA_ESCENARIO_GRUPO!A1:M1000",
    TOTAL_BENEFICIARIOS_ESCENARIO: "TOTAL_BENEFICIARIOS_ESCENARIO!A1:E1000",
    ESQUEMAS: "ESQUEMAS!A1:T1000",
    HORARIIOS: "HORARIOS_PRACT!A1:O1000",
    HORARIOS: "HORARIOS!A1:S1000",
    Esc_Practica: "ESC_PRACTICA!A1:T1000",
    Rel_Esc_Practica: "REL_ESC_PRACTICA!A1:E1000",
    HISTORICO: "HISTORICO!A1:K5000",
    ESTADISTICAS: "ESTADISTICAS!A1:R5000",
    RESUMEN_ASIGNATURAS: "RESUMEN_ASIGNATURAS!A1:L1000",
    Acciones: "Acciones!A1:AF1000",
  };
  return ranges[sheetName];
};

//Función para manejar las solicitudes de hojas de cálculo
const handleSheetRequest = async (req, res, spreadsheetId) => {
  try {
    const { sheetName } = req.body;
    const range = getSheetRange(sheetName);

    console.log(`🌐 Solicitud para hoja: ${sheetName}, Range: ${range}`);
    console.log(`📅 Timestamp de la solicitud: ${new Date().toISOString()}`);

    if (!range) {
      console.log(
        "Hojas disponibles:",
        Object.keys({
          Programas: "PROGRAMAS!A1:BC5000",
          Seguimientos: "SEGUIMIENTOS!A1:N10000",
          Permisos: "PERMISOS!A1:E1000",
          Proc_X_Doc: "PROC_X_PROG_DOCS!A1:E5000",
          Proc_Fases: "PROC_FASES!A1:F1000",
          Proc_Fases_Sup: "PROC_FASES!Q:S1000",
          Proc_X_Prog: "PROC_X_PROG!A1:C5000",
          Proc_Fases_Doc: "PROC_FASES!I1:L1000",
          Act_x_Prog_Est: "ACT_X_PROG_ESTADOS!A1:D1000",
          Asig_X_Prog: "ASIG_X_PROG!A1:D1000",
          ASIGNATURAS: "ASIGNATURAS!A1:K1000",
          PRACTICAS: "PRACTICAS!A1:K1000",
          PRACTICA_ESCENARIO: "PRACTICA_ESCENARIO!A1:S1000",
          PRACTICA_ESCENARIO_GRUPO: "PRACTICA_ESCENARIO_GRUPO!A1:M1000",
          TOTAL_BENEFICIARIOS_ESCENARIO: "TOTAL_BENEFICIARIOS_ESCENARIO!A1:E1000",
          HORARIIOS: "HORARIOS_PRACT!A1:O1000",
          ESQUEMAS: "ESQUEMAS!A1:T1000",
          Esc_Practica: "ESC_PRACTICA!A1:T1000",
          Rel_Esc_Practica: "REL_ESC_PRACTICA!A1:E1000",
          HISTORICO: "HISTORICO!A1:K5000",
          ESTADISTICAS: "ESTADISTICAS!A1:R5000",
          RESUMEN_ASIGNATURAS: "RESUMEN_ASIGNATURAS!A1:L1000",
          Acciones: "Acciones!A1:AF1000",
        }),
      );
      return res
        .status(400)
        .json({ error: `Nombre de hoja no válido: ${sheetName}` });
    }

    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    const rawValues = response.data.values;
    const processedData = sheetValuesToObject(rawValues);

    console.log(`📊 Datos extraídos de ${sheetName}:`);
    console.log(`  - Filas totales: ${rawValues ? rawValues.length : 0}`);
    console.log(
      `  - Objetos procesados: ${processedData ? processedData.length : 0}`,
    );
    if (rawValues && rawValues.length > 0) {
      console.log(`  - Columnas: ${rawValues[0] ? rawValues[0].length : 0}`);
      console.log(
        `  - Headers: ${JSON.stringify(rawValues[0]?.slice(0, 10))}...`,
      );
    }

    res.json({
      status: true,
      data: processedData,
    });
  } catch (error) {
    console.log(`Error en la solicitud para ${req.body.sheetName}:`, error);
    res.json({
      status: false,
      error: `Error en la solicitud para ${req.body.sheetName}: ${error.message}`,
    });
  }
};

//Función para enviar datos a las hojas de cálculo
router.post("/sendData", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    console.log("=== /sendData - Guardando datos ===");
    console.log("📋 Hoja destino:", sheetName);
    console.log("📝 Datos a insertar:", JSON.stringify(insertData));
    console.log("📅 Timestamp:", new Date().toISOString());

    const spreadsheetId = "1GQY2sWovU3pIBk3NyswSIl_bkCi86xIwCjbMqK_wIAE";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1;
    const updatedRange = `${range}!A${nextRow}`;

    console.log("📍 Fila actual:", currentValues ? currentValues.length : 0);
    console.log("📍 Siguiente fila:", nextRow);
    console.log("📍 Rango de actualización:", updatedRange);

    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      console.log("✅ Datos insertados correctamente en la fila", nextRow);
      return res
        .status(200)
        .json({
          success: "Se insertó correctamente",
          status: true,
          row: nextRow,
        });
    } else {
      console.log("❌ Error al insertar datos:", sheetsResponse);
      return res.status(400).json({ error: "No se insertó", status: false });
    }
  } catch (error) {
    console.error("❌ Error en /sendData:", error);
    return res
      .status(400)
      .json({
        error: "Error en la conexión",
        status: false,
        details: error.message,
      });
  }
});

const obtenerMaestroEsceulas = async () => {
  const sheets = google.sheets({ version: "v4", auth: jwtClient });

  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: "1M7yNDsfjAxE7WdTFMqIEPGTCHK9zOf7DlNIETaMk3RI",
    range: "Acciones!A1:AF2000",
  });

  return sheetValuesToObject(response.data.values);
};

const obtenerMaestroDepartamentos = async () => {
  const sheets = google.sheets({ version: "v4", auth: jwtClient });

  const response = await sheets.spreadsheets.values.get({
    spreadsheetId: "170fPAwZbZTBwetu-bRKoGhBjnIU5WUfEvPfWdKRGEOM",
    range: "Acciones!A1:AF1000",
  });

  return sheetValuesToObject(response.data.values);
};

const sheetHandlers = {
  maestroEsceulas: obtenerMaestroEsceulas,
  maestroDepartamentos: obtenerMaestroDepartamentos,
};

router.post("/getSheetMaestros", async (req, res) => {
  try {
    const { sheet } = req.body;

    const handler = sheetHandlers[sheet];

    if (!handler) {
      return res.status(400).json({
        status: false,
        error: "Hoja no válida",
      });
    }

    const data = await handler();

    res.json({
      status: true,
      data,
    });
  } catch (error) {
    console.error("Error obteniendo la hoja:", error);

    res.status(500).json({
      status: false,
      error: error.message,
    });
  }
});


//Función para obtener datos de las hojas de cálculo principales
router.post("/", (req, res) =>
  handleSheetRequest(req, res, "1GQY2sWovU3pIBk3NyswSIl_bkCi86xIwCjbMqK_wIAE"),
);

//Función para actualizar una fila de seguimiento
router.post("/updateSeguimientoRow", async (req, res) => {
  try {
    const { searchData, updateData } = req.body;
    console.log("=== /updateSeguimientoRow ===");
    console.log("Buscando:", searchData);
    console.log("Actualizando a:", updateData);

    const spreadsheetId = "1GQY2sWovU3pIBk3NyswSIl_bkCi86xIwCjbMqK_wIAE";
    const range = "SEGUIMIENTOS!A1:N10000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    const currentValues = responseSheet.data.values;
    if (!currentValues || currentValues.length === 0) {
      return res
        .status(404)
        .json({ error: "No se encontraron datos", status: false });
    }

    // Buscar la fila que coincida con los criterios
    // Columnas: A=id_programa, B=timestamp, C=mensaje, D=riesgo, E=usuario, F=topic, G=url_adjunto, H=fase
    const rowIndex = currentValues.findIndex((row, index) => {
      if (index === 0) return false; // Saltar encabezado
      return (
        row[0] === searchData.id_programa &&
        row[1] === searchData.timestamp &&
        row[4] === searchData.usuario &&
        row[5] === searchData.topic
      );
    });

    if (rowIndex === -1) {
      console.log("❌ No se encontró la fila");
      return res
        .status(404)
        .json({ error: "Seguimiento no encontrado", status: false });
    }

    console.log("📍 Fila encontrada:", rowIndex + 1);

    const updatedRange = `SEGUIMIENTOS!A${rowIndex + 1}:N${rowIndex + 1}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [updateData] },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      console.log("✅ Seguimiento actualizado correctamente");
      return res
        .status(200)
        .json({ success: "Seguimiento actualizado", status: true });
    } else {
      return res.status(400).json({ error: "No se actualizó", status: false });
    }
  } catch (error) {
    console.error("❌ Error en /updateSeguimientoRow:", error);
    return res
      .status(400)
      .json({
        error: "Error en la conexión",
        status: false,
        details: error.message,
      });
  }
});

//Función para eliminar una fila de seguimiento
router.post("/deleteSeguimientoRow", async (req, res) => {
  try {
    const { searchData } = req.body;
    console.log("=== /deleteSeguimientoRow ===");
    console.log("Buscando para eliminar:", searchData);

    const spreadsheetId = "1GQY2sWovU3pIBk3NyswSIl_bkCi86xIwCjbMqK_wIAE";
    const range = "SEGUIMIENTOS!A1:N10000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    const currentValues = responseSheet.data.values;
    if (!currentValues || currentValues.length === 0) {
      return res
        .status(404)
        .json({ error: "No se encontraron datos", status: false });
    }

    // Buscar la fila que coincida con los criterios
    const rowIndex = currentValues.findIndex((row, index) => {
      if (index === 0) return false; // Saltar encabezado
      return (
        row[0] === searchData.id_programa &&
        row[1] === searchData.timestamp &&
        row[4] === searchData.usuario &&
        row[5] === searchData.topic
      );
    });

    if (rowIndex === -1) {
      console.log("❌ No se encontró la fila para eliminar");
      return res
        .status(404)
        .json({ error: "Seguimiento no encontrado", status: false });
    }

    console.log("📍 Fila a eliminar:", rowIndex + 1);

    // Limpiar la fila (poner valores vacíos)
    const emptyRow = ["", "", "", "", "", "", "", "", "", "", "", ""];
    const updatedRange = `SEGUIMIENTOS!A${rowIndex + 1}:N${rowIndex + 1}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [emptyRow] },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      console.log("✅ Seguimiento eliminado correctamente");
      return res
        .status(200)
        .json({ success: "Seguimiento eliminado", status: true });
    } else {
      return res.status(400).json({ error: "No se eliminó", status: false });
    }
  } catch (error) {
    console.error("❌ Error en /deleteSeguimientoRow:", error);
    return res
      .status(400)
      .json({
        error: "Error en la conexión",
        status: false,
        details: error.message,
      });
  }
});

//Función para enviar datos a la hoja de cálculo de Docencia y Servicio
router.post("/sendDocServ", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1;
    const updatedRange = `${range}!A${nextRow}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });
    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Se insertó correctamente", status: true });
    } else {
      return res.status(400).json({ error: "No se insertó", status: false });
    }
  } catch (error) {
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

// Inserta o actualiza el responsable de coordinación de un escenario.
// La llave lógica es id_programa + id_escenario.
router.post("/upsertResponsableEscenario", async (req, res) => {
  try {
    const { row, id_programa, id_escenario } = req.body;
    if (!Array.isArray(row) || !id_programa || !id_escenario) {
      return res.status(400).json({ status: false, error: "Datos incompletos" });
    }

    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "RESPONSABLES_ESCENARIO!A1:I1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const values = responseSheet.data.values || [];
    const headers = values[0] || [];
    const normalize = (value) =>
      String(value || "")
        .toLowerCase()
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^a-z0-9]/g, "");
    const programIndex = headers.findIndex((header) =>
      ["idprograma", "programa"].includes(normalize(header)),
    );
    const scenarioIndex = headers.findIndex((header) =>
      ["idescenario", "escenario"].includes(normalize(header)),
    );
    const matchIndex = values.slice(1).findIndex((candidate) => {
      const candidateProgram = candidate[programIndex >= 0 ? programIndex : 2];
      const candidateScenario = candidate[scenarioIndex >= 0 ? scenarioIndex : 3];
      return (
        String(candidateProgram || "").trim() === String(id_programa).trim() &&
        String(candidateScenario || "").trim() === String(id_escenario).trim()
      );
    });
    const rowIndex = matchIndex >= 0 ? matchIndex + 2 : values.length + 1;
    const updatedRange = `RESPONSABLES_ESCENARIO!A${rowIndex}:I${rowIndex}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [row.slice(0, 9)] },
      key: process.env.key,
    });
    return res.status(200).json({
      status: sheetsResponse.status === 200,
      updated: matchIndex >= 0,
      row: rowIndex,
    });
  } catch (error) {
    console.error("Error al guardar responsable por escenario:", error);
    return res.status(400).json({ status: false, error: "No se pudo guardar el responsable" });
  }
});

// Reemplaza notas por escenario o servicios por práctica-escenario.
// Se conservan nueve columnas y se identifica el alcance por programa + su llave correspondiente.
router.post("/replacePracticaEscenarioDetails", async (req, res) => {
  try {
    const {
      sheetName: requestSheetName,
      targetSheetName,
      rows = [],
      id_programa,
      id_practica_escenario,
      id_escenario,
    } = req.body;
    const sheetName = targetSheetName || requestSheetName;
    const allowedSheets = new Set([
      "NOTAS_PRACTICA_ESCENARIO",
      "SERVICIOS_PRACTICA_ESCENARIO",
    ]);
    if (!allowedSheets.has(sheetName) || !id_programa || (!id_practica_escenario && !id_escenario)) {
      return res.status(400).json({ status: false, error: "Datos incompletos" });
    }
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = `${sheetName}!A1:I1000`;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const values = responseSheet.data.values || [];
    const headers = values[0] || [];
    const normalize = (value) =>
      String(value || "")
        .toLowerCase()
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^a-z0-9]/g, "");
    const programIndex = headers.findIndex((header) => normalize(header) === "idprograma");
    const relationIndex = headers.findIndex((header) => normalize(header) === "idpracticaescenario");
    const scenarioIndex = headers.findIndex((header) => normalize(header) === "idescenario");
    const scopeValue = id_practica_escenario || id_escenario;
    const scopeIndex = id_practica_escenario
      ? (relationIndex >= 0 ? relationIndex : 2)
      : (scenarioIndex >= 0 ? scenarioIndex : 4);
    const matchingRows = [];
    values.slice(1).forEach((candidate, index) => {
      const candidateProgram = candidate[programIndex >= 0 ? programIndex : 1];
      const candidateScope = candidate[scopeIndex];
      if (
        String(candidateProgram || "").trim() === String(id_programa).trim() &&
        String(candidateScope || "").trim() === String(scopeValue).trim()
      ) {
        matchingRows.push(index + 2);
      }
    });
    for (const rowNumber of matchingRows) {
      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${sheetName}!A${rowNumber}:I${rowNumber}`,
        valueInputOption: "RAW",
        resource: { values: [["", "", "", "", "", "", "", "", ""]] },
        key: process.env.key,
      });
    }
    if (Array.isArray(rows) && rows.length > 0) {
      const nextRow = Math.max(values.length + 1, 2);
      await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `${sheetName}!A${nextRow}:I${nextRow + rows.length - 1}`,
        valueInputOption: "RAW",
        resource: { values: rows.map((row) => row.slice(0, 9)) },
        key: process.env.key,
      });
    }
    return res.status(200).json({ status: true, replaced: matchingRows.length });
  } catch (error) {
    console.error("Error al reemplazar detalles práctica-escenario:", error);
    return res.status(400).json({ status: false, error: "No se pudieron guardar los detalles" });
  }
});

// Inserta o actualiza un resumen por la llave lógica programa + asignatura + período.
// Esto evita duplicados aunque una fila histórica no tenga un ID válido.
router.post("/upsertResumenAsignatura", async (req, res) => {
  try {
    const { row, id_programa, id_asignatura, numero_periodo } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "RESUMEN_ASIGNATURAS!A1:L1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const values = response.data.values || [];
    const headers = (values[0] || []).map((header) =>
      String(header || "")
        .toLowerCase()
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .replace(/[^a-z0-9]/g, ""),
    );
    const findHeader = (...names) => {
      const wanted = names.map((name) =>
        String(name)
          .toLowerCase()
          .normalize("NFD")
          .replace(/[\u0300-\u036f]/g, "")
          .replace(/[^a-z0-9]/g, ""),
      );
      return headers.findIndex((header) => wanted.includes(header));
    };
    const programIndex = findHeader("id_programa", "programa");
    const subjectIndex = findHeader("id_asignatura", "asignatura");
    const periodIndex = findHeader("numero_periodo", "periodo");
    const match = values.slice(1).findIndex((candidate) => {
      const program = programIndex >= 0 ? candidate[programIndex] : candidate[1];
      const subject = subjectIndex >= 0 ? candidate[subjectIndex] : candidate[2];
      const period = periodIndex >= 0 ? candidate[periodIndex] : candidate[3];
      return (
        String(program || "").trim() === String(id_programa || "").trim() &&
        String(subject || "").trim() === String(id_asignatura || "").trim() &&
        String(period || "").trim() === String(numero_periodo || "").trim()
      );
    });
    const rowIndex = match >= 0 ? match + 2 : values.length + 1;
    const updatedRange = `RESUMEN_ASIGNATURAS!A${rowIndex}:L${rowIndex}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [row] },
      key: process.env.key,
    });
    return res.status(200).json({
      status: sheetsResponse.status === 200,
      updated: match >= 0,
      row: rowIndex,
    });
  } catch (error) {
    return res.status(400).json({
      status: false,
      error: "No se pudo guardar el resumen de asignatura",
    });
  }
});

//Función para obtener datos de la hoja de cálculo de Docencia y Servicio
router.post("/docServ", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    let range;
    switch (req.body.sheetName) {
      case "Asig_X_Prog":
        range = "ASIG_X_PROG!A1:E1000";
        break;
      case "Esc_Practica":
        range = "ESC_PRACTICA!A1:T1000";
        break;
      case "Rel_Esc_Practica":
        range = "REL_ESC_PRACTICA!A1:G1000";
        break;
      case "Horario":
        range = "HORARIOS_PRACT!A1:B1000";
        break;
      case "firmas":
        range = "FIRMAS!A1:G1000";
        break;
      case "anexos":
        range = "ANEXOS_TEC!A1:AM1000";
        break;
      case "Programas":
        range = "PROGRAMAS!A1:AH1000";
        break;
      case "ASIGNATURAS":
        range = "ASIGNATURAS!A1:K1000";
        break;
      case "PRACTICAS":
        range = "PRACTICAS!A1:K1000";
        break;
      case "PRACTICA_ESCENARIO":
        range = "PRACTICA_ESCENARIO!A1:S1000";
        break;
      case "PRACTICA_ESCENARIO_GRUPO":
        range = "PRACTICA_ESCENARIO_GRUPO!A1:M1000";
        break;
      case "TOTAL_BENEFICIARIOS_ESCENARIO":
        range = "TOTAL_BENEFICIARIOS_ESCENARIO!A1:E1000";
        break;
      case "ESQUEMAS":
        range = "ESQUEMAS!A1:T1000";
        break;
      case "HORARIOS":
        range = "HORARIOS!A1:S1000";
        break;
      case "RESUMEN_ASIGNATURAS":
        range = "RESUMEN_ASIGNATURAS!A1:L1000";
        break;
      case "RESPONSABLES_ESCENARIO":
        range = "RESPONSABLES_ESCENARIO!A1:I1000";
        break;
      case "NOTAS_PRACTICA_ESCENARIO":
        range = "NOTAS_PRACTICA_ESCENARIO!A1:I1000";
        break;
      case "SERVICIOS_PRACTICA_ESCENARIO":
        range = "SERVICIOS_PRACTICA_ESCENARIO!A1:I1000";
        break;
      default:
        return res.status(400).json({ error: "Nombre de hoja no válido" });
    }

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const data = sheetValuesToObject(response.data.values || []);
    // Evitar imprimir toda la hoja: ESQUEMAS, HORARIOS y los grupos pueden
    // contener cientos de filas y el log completo hace que Vercel agote el
    // tiempo de ejecución antes de responder al wizard.
    console.log(`docServ ${req.body.sheetName}: ${data.length} filas`);
    res.json({
      status: true,
      data,
    });
  } catch (error) {
    console.log("error", error);
    res.json({
      status: false,
    });
  }
});

//Función para enviar datos a la hoja de cálculo de Seguimiento PM
router.post("/sendSeguimiento", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    const spreadsheetId = "1BgbiYkp78ylBiiEgjAqPmBze5-aj-GQ081_tFaKw7ys";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1;
    const updatedRange = `${range}!A${nextRow}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });
    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Se insertó correctamente", status: true });
    } else {
      return res.status(400).json({ error: "No se insertó", status: false });
    }
  } catch (error) {
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

//Función para obtener datos de la hoja de cálculo de Seguimiento PM
router.post("/seguimiento", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1BgbiYkp78ylBiiEgjAqPmBze5-aj-GQ081_tFaKw7ys";
    let range;
    switch (req.body.sheetName) {
      case "Programas_pm":
        range = "PROGRAMAS_PM!A1:AZ1000";
        break;
      case "Escuela_om":
        range = "ESCUELAS!A1:AZ1000";
        break;
      case "Programas":
        range = "PROGRAMAS!A1:AZ1000";
        break;
      default:
        return res.status(400).json({ error: "Nombre de hoja no válido" });
    }

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    console.log(sheetValuesToObject(response.data.values));
    res.json({
      status: true,
      data: sheetValuesToObject(response.data.values),
    });
  } catch (error) {
    console.log("error", error);
    res.json({
      status: false,
    });
  }
});

//Función para actualizar los datos de la hoja de cálculo de Seguimiento PM
router.post("/updateSeguimiento", async (req, res) => {
  try {
    const { updateData, id, sheetName } = req.body;
    console.log("Datos recibidos:", req.body);

    if (!updateData || !id || !sheetName) {
      return res.status(400).json({ error: "Datos faltantes", status: false });
    }

    const spreadsheetId = "1BgbiYkp78ylBiiEgjAqPmBze5-aj-GQ081_tFaKw7ys";
    const range = `${sheetName}!A1:Z1000`;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;

    const rowIndex = currentValues.findIndex((row) => row[0] == id);
    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    const updatedRange = `${sheetName}!A${rowIndex + 1}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [updateData] },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Se actualizó correctamente", status: true });
    } else {
      return res.status(400).json({ error: "No se actualizó", status: false });
    }
  } catch (error) {
    console.error("Error en la conexión:", error);
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

//Función para enviar los datos a la hoja de cálculo Reportes Actividades
router.post("/sendReport", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    const spreadsheetId = "1R4Ugfx43AoBjxjsEKYl7qZsAY8AfFNUN_gwcqETwgio";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1;
    const updatedRange = `${range}!A${nextRow}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });
    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Se insertó correctamente", status: true });
    } else {
      return res.status(400).json({ error: "No se insertó", status: false });
    }
  } catch (error) {
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

//Función para limpiar los datos de la hoja de cálculo Reportes Actividades
router.post("/clearSheet", async (req, res) => {
  const { spreadsheetId, sheetName } = req.body;
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    await sheets.spreadsheets.values.clear({
      spreadsheetId,
      range: `${sheetName}!A2:Z`,
      key: process.env.key,
    });
    res.status(200).send("Hoja limpiada correctamente");
  } catch (error) {
    console.error("Error al limpiar la hoja:", error);
    res.status(500).send("Error al limpiar la hoja");
  }
});

// Endpoint para subir archivos a Google Drive
router.post("/upload", upload.single("file"), async (req, res) => {
  try {
    if (!req.file) {
      return res
        .status(400)
        .json({ success: false, message: "No se subió ningún archivo" });
    }

    const scenarioName = req.body.scenarioName || "Archivos Generales";

    // 1. Buscar si la carpeta del escenario ya existe
    const folderQuery = `mimeType='application/vnd.google-apps.folder' and name='${scenarioName}' and '${parentFolderId}' in parents and trashed=false`;
    let folderResponse = await drive.files.list({
      q: folderQuery,
      fields: "files(id, name)",
      spaces: "drive",
    });

    let folderId;
    if (folderResponse.data.files.length > 0) {
      // La carpeta ya existe
      folderId = folderResponse.data.files[0].id;
    } else {
      // La carpeta no existe, hay que crearla
      const folderMetadata = {
        name: scenarioName,
        mimeType: "application/vnd.google-apps.folder",
        parents: [parentFolderId],
      };
      const newFolder = await drive.files.create({
        resource: folderMetadata,
        fields: "id",
      });
      folderId = newFolder.data.id;
    }

    // 2. Subir el archivo a la carpeta del escenario
    const fileMetadata = {
      name: req.file.originalname,
      parents: [folderId],
    };
    const media = {
      mimeType: req.file.mimetype,
      body: stream.Readable.from(req.file.buffer),
    };

    const uploadedFile = await drive.files.create({
      resource: fileMetadata,
      media: media,
      fields: "id, webViewLink",
    });

    // 3. Hacer el archivo públicamente visible (opcional pero recomendado para URLs)
    await drive.permissions.create({
      fileId: uploadedFile.data.id,
      resource: {
        role: "reader",
        type: "anyone",
      },
    });

    // 4. Devolver la URL del archivo
    res.json({
      success: true,
      message: "Archivo subido correctamente a Google Drive",
      fileUrl: uploadedFile.data.webViewLink,
    });
  } catch (error) {
    console.error("Error al subir el archivo a Google Drive:", error);
    res
      .status(500)
      .json({ success: false, message: "Error interno al subir el archivo" });
  }
});

//Función para editar los detalles de los programas
app.post("/updateData", async (req, res) => {
  try {
    const {
      id,
      Sede,
      Facultad,
      Escuela,
      Departamento,
      Sección,
      "Nivel de Formación": NivelFormacion,
      "Titulo a Conceder": Titulo,
      Jornada,
      Modalidad,
      Créditos,
      Periodicidad,
      Duración,
      "Fecha RRC": FechaRRC,
      "Fecha RAAC": FechaRAAC,
      Acreditable,
      Contingencia,
    } = req.body;
    if (!id) {
      return res.status(400).json({ error: "ID faltante", status: false });
    }

    const spreadsheetId = "1GQY2sWovU3pIBk3NyswSIl_bkCi86xIwCjbMqK_wIAE";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const range = "PROGRAMAS!A1:AE1000";
    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
    });
    const rows = response.data.values;

    const rowIndex = rows.findIndex((row) => row[29] == id);
    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    const updatedRow = [
      rows[rowIndex][0], // Programa Académico
      rows[rowIndex][1], // Snies
      Sede,
      Facultad,
      Escuela,
      Departamento,
      Sección,
      NivelFormacion, //posgrado/pregrado
      rows[rowIndex][8], // nivel de formacion
      Titulo,
      Jornada,
      Modalidad,
      Créditos,
      Periodicidad,
      Duración,
      rows[rowIndex][15], // Cupos
      Acreditable, // Acreditable
      rows[rowIndex][17], // Estado
      rows[rowIndex][18], // Tipo de Creación
      rows[rowIndex][19], // RC Vigente
      rows[rowIndex][20], // FechaExpedRC
      rows[rowIndex][21], // DuracionRC
      FechaRRC,
      rows[rowIndex][23], // Fase RRC
      rows[rowIndex][24], // AC Vigente
      rows[rowIndex][25], // FechaExpedAC
      rows[rowIndex][26], // DuracionAC
      FechaRAAC,
      rows[rowIndex][28], // FASE RAC
      id,
      rows[rowIndex][30], // AAC_1A
      rows[rowIndex][31], // MOD
      rows[rowIndex][32], // MOD_SUS
      Contingencia,
    ];

    const updateRange = `PROGRAMAS!A${rowIndex + 1}:AH${rowIndex + 1}`;
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updateRange,
      valueInputOption: "RAW",
      resource: { values: [updatedRow] },
    });

    res
      .status(200)
      .json({ success: "Datos actualizados correctamente", status: true });
  } catch (error) {
    console.error("Error al actualizar datos:", error);
    res
      .status(500)
      .json({
        error: "Error al actualizar datos",
        details: error.message,
        status: false,
      });
  }
});

//Función para obtener los anexos de la hoja de calculo de Docencia y Servicio
router.post("/getAnexos", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "ANEXOS_TEC!A1:AO1000";

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    res.json({
      status: true,
      data: sheetValuesToObject(response.data.values), // Convierte los valores de la hoja en objetos
    });
  } catch (error) {
    console.log("Error en la solicitud:", error);
    res.json({
      status: false,
      error: "Error en la solicitud",
    });
  }
});

//Función para actualizar los anexos de la hoja de calculo de Docencia y Servicio
router.post("/updateAnexo", async (req, res) => {
  try {
    const { updateData, id } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "ANEXOS_TEC!A1:AO1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;

    // Encontrar la fila con el ID especificado
    const rowIndex = currentValues.findIndex((row) => row[0] == id);
    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    if (/^(aprobado|aprobada|si|sí|true)$/i.test(String(currentValues[rowIndex][40] || "").trim())) {
      return res.status(423).json({
        error: "El anexo técnico ya fue aprobado y no puede modificarse",
        status: false,
      });
    }

    const updatedRange = `ANEXOS_TEC!A${rowIndex + 1}:AO${rowIndex + 1}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [updateData] },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Se actualizó correctamente", status: true });
    } else {
      return res.status(400).json({ error: "No se actualizó", status: false });
    }
  } catch (error) {
    console.error("Error en la conexión:", error);
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

//Función para eliminar los anexos de la hoja de calculo de Docencia y Servicio
router.post("/deleteAnexo", async (req, res) => {
  try {
    const { id } = req.body;

    if (!id) {
      return res.status(400).json({ error: "ID faltante" }); // Verifica si el ID está presente en el request
    }

    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "ANEXOS_TEC!A1:AO1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    const currentValues = responseSheet.data.values;
    const rowIndex = currentValues.findIndex((row) => row[0] == id);

    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    if (/^(aprobado|aprobada|si|sí|true)$/i.test(String(currentValues[rowIndex][40] || "").trim())) {
      return res.status(423).json({
        error: "El anexo técnico ya fue aprobado y no puede eliminarse",
        status: false,
      });
    }

    const emptyRow = ["", "", "", "", "", "", "", "", "", "", "", "", ""];
    const updateRange = `ANEXOS_TEC!A${rowIndex + 1}:AO${rowIndex + 1}`;

    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updateRange,
      valueInputOption: "RAW",
      resource: { values: [emptyRow] },
      key: process.env.key,
    });

    res
      .status(200)
      .json({ success: "Anexo eliminado correctamente", status: true });
  } catch (error) {
    console.error("Error en la eliminación:", error);
    res.status(400).json({ error: "Error en la eliminación", status: false });
  }
});

//Función para enviar los datos de la práctica a la hoja de cálculo de Docencia y Servicio
router.post("/sendPractice", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    // Obtener los datos actuales para calcular la siguiente fila disponible
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1; // Calcular la siguiente fila
    const updatedRange = `${range}!A${nextRow}`;

    // Insertar los datos en la siguiente fila
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Solicitud guardada correctamente", status: true });
    } else {
      return res
        .status(400)
        .json({ error: "Error al guardar la solicitud", status: false });
    }
  } catch (error) {
    console.error("Error en la conexión:", error);
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

router.post("/saveScenarioTotals", async (req, res) => {
  try {
    const { id_programa, id_escenario, totals } = req.body;
    const programId = String(id_programa || "").trim();
    const scenarioId = String(id_escenario || "").trim();
    const allowedTotalFields = new Set([
      "total_estudiantes_beneficiados",
      "total_estudiantes_practica_simultanea_sede",
    ]);

    if (!programId || !scenarioId || !totals || typeof totals !== "object" || Array.isArray(totals)) {
      return res.status(400).json({
        error: "Programa, escenario o totales no válidos",
        status: false,
      });
    }

    const entries = Object.entries(totals);
    if (
      !entries.length ||
      entries.some(
        ([field, value]) =>
          !allowedTotalFields.has(field) ||
          (value !== "" &&
            (!/^\d+$/.test(String(value)) || Number(value) < 0)),
      )
    ) {
      return res.status(400).json({
        error: "Campos de total o valores no válidos",
        status: false,
      });
    }

    const normalizeHeader = (value) =>
      String(value || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .replace(/[^a-z0-9]/g, "");
    const normalizeId = (value) => String(value || "").trim().toLowerCase();
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "TOTAL_BENEFICIARIOS_ESCENARIO!A1:E1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const rows = responseSheet.data.values || [];
    const headers = rows[0] || [];
    const columnIndexes = {
      id: headers.findIndex((header) => normalizeHeader(header) === "idtotal"),
      program: headers.findIndex(
        (header) => normalizeHeader(header) === "idprograma",
      ),
      scenario: headers.findIndex(
        (header) => normalizeHeader(header) === "idescenario",
      ),
    };
    entries.forEach(([field]) => {
      columnIndexes[field] = headers.findIndex(
        (header) => normalizeHeader(header) === normalizeHeader(field),
      );
    });

    if (Object.values(columnIndexes).some((index) => index < 0)) {
      return res.status(400).json({
        error: "Faltan encabezados requeridos en la hoja de totales",
        status: false,
      });
    }

    const rowIndex = rows.findIndex(
      (row, index) =>
        index > 0 &&
        normalizeId(row[columnIndexes.program]) === normalizeId(programId) &&
        normalizeId(row[columnIndexes.scenario]) === normalizeId(scenarioId),
    );
    const columnName = (index) => {
      let column = "";
      let dividend = index + 1;
      while (dividend > 0) {
        const remainder = (dividend - 1) % 26;
        column = String.fromCharCode(65 + remainder) + column;
        dividend = Math.floor((dividend - 1) / 26);
      }
      return column;
    };

    if (rowIndex > 0) {
      const data = entries.map(([field, value]) => ({
        range: `TOTAL_BENEFICIARIOS_ESCENARIO!${columnName(
          columnIndexes[field],
        )}${rowIndex + 1}`,
        values: [[String(value)]],
      }));
      const sheetsResponse = await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId,
        resource: { valueInputOption: "RAW", data },
        key: process.env.key,
      });
      if (sheetsResponse.status !== 200) {
        return res.status(400).json({
          error: "No se pudo guardar el total del escenario",
          status: false,
        });
      }
    } else {
      const newRow = Array(headers.length).fill("");
      newRow[columnIndexes.id] = `${programId}-${scenarioId}`;
      newRow[columnIndexes.program] = programId;
      newRow[columnIndexes.scenario] = scenarioId;
      entries.forEach(([field, value]) => {
        newRow[columnIndexes[field]] = String(value);
      });
      const sheetsResponse = await sheets.spreadsheets.values.update({
        spreadsheetId,
        range: `TOTAL_BENEFICIARIOS_ESCENARIO!A${rows.length + 1}`,
        valueInputOption: "RAW",
        resource: { values: [newRow] },
        key: process.env.key,
      });
      if (sheetsResponse.status !== 200) {
        return res.status(400).json({
          error: "No se pudo guardar el total del escenario",
          status: false,
        });
      }
    }

    return res.status(200).json({
      success: "Totales del escenario actualizados correctamente",
      status: true,
    });
  } catch (error) {
    console.error("Error guardando totales del escenario:", error);
    return res.status(400).json({
      error: error.message || "Error en la conexión",
      status: false,
    });
  }
});

router.post("/updatePracticeFields", async (req, res) => {
  try {
    const { id, fields } = req.body;
    const fieldHeaders = {
      observa: [
        "observa",
        "observaalprofesorduracionensemanas",
      ],
      actuaguiadoasesorado: [
        "actuaguiadoasesorado",
        "actuaguiadoasesoradoconacompanamientodirectodeldocenteduracionensemanas",
      ],
      actuaobservado: [
        "actuaobservado",
        "actuaobservadoconacompanamientodirectodelprofesorduracionensemanas",
      ],
      maxestudiantessimultanea: [
        "maxestudiantessimultanea",
        "numeromaximodeestudiantesenpracticasimultanea",
      ],
      gruposestudiantesdia: [
        "gruposestudiantesdia",
        "numerodegruposdeestudiantesquerealizaranlapracticaorotacionaldia",
        "numerodegruposdeestudiantesquerealizaranlapracticaorotacionaldiaenelescenario",
      ],
      maxestudiantesescenariodia: [
        "maxestudiantesescenariodia",
        "maximonumerodeestudiantesquepodriandesarrollarlapracticaorotacionporelescenarioaldia",
      ],
      gruposdiferentessemana: [
        "gruposdiferentessemana",
        "totaldegruposdediferentesestudiantesquepodriandesarrollarlapracticaorotacionenelescenarioalasemana",
      ],
      vecesprogramadaperiodo: [
        "vecesprogramadaperiodo",
        "numerodevecesqueseprogramaralapracticaorotacionalolargodelperiodoacademicodelprograma",
      ],
      maxbeneficiariospractica: [
        "maxbeneficiariospractica",
        "maximonumerodeestudiantesbeneficiariosdeles" +
          "cenariodiscriminadoporpracticaorotacion",
      ],
      maxbeneficiariosperiodo: [
        "maxbeneficiariosperiodo",
        "maximonumerodeestudiantesbeneficiariosdelescenarioagrupadosporperiodoacademico",
      ],
      actividadeseditadas: ["actividadeseditadas"],
    };
    const allowedFields = new Set(Object.keys(fieldHeaders));
    const integerFields = new Set([
      "maxestudiantessimultanea",
      "gruposestudiantesdia",
      "maxestudiantesescenariodia",
      "gruposdiferentessemana",
      "vecesprogramadaperiodo",
      "maxbeneficiariospractica",
      "maxbeneficiariosperiodo",
    ]);
    const textFields = new Set(["actividadeseditadas"]);
    const normalizeHeader = (value) =>
      String(value || "")
        .normalize("NFD")
        .replace(/[\u0300-\u036f]/g, "")
        .toLowerCase()
        .replace(/[^a-z0-9]/g, "");

    if (!id || !fields || typeof fields !== "object" || Array.isArray(fields)) {
      return res.status(400).json({ error: "Datos faltantes", status: false });
    }

    const entries = Object.entries(fields);
    if (
      !entries.length ||
      entries.some(
        ([field, value]) =>
          !allowedFields.has(normalizeHeader(field)) ||
          (textFields.has(normalizeHeader(field))
            ? typeof value !== "string"
            : !(
                value === "" ||
                ((typeof value === "string" || typeof value === "number") &&
                  String(value).trim() !== "" &&
                  Number.isFinite(Number(value)) &&
                  Number(value) >= 0 &&
                  (!integerFields.has(normalizeHeader(field)) ||
                    Number.isInteger(Number(value))))
              )),
      )
    ) {
      return res.status(400).json({
        error: "Campos de práctica o valores no válidos",
        status: false,
      });
    }

    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "PRACTICA_ESCENARIO!A1:S1000";
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const rows = responseSheet.data.values || [];
    const headers = rows[0] || [];
    const normalizeId = (value) =>
      String(value || "")
        .trim()
        .toLowerCase();
    const rowIndex = rows.findIndex(
      (row, index) =>
        index > 0 && normalizeId(row[0]) === normalizeId(id),
    );

    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    const data = entries.map(([field, value]) => {
      const normalizedField = normalizeHeader(field);
      const columnIndex = headers.findIndex(
        (header) =>
          fieldHeaders[normalizedField]?.includes(normalizeHeader(header)),
      );
      if (columnIndex === -1) {
        throw new Error(`No se encontró la columna ${field}`);
      }

      let column = "";
      let dividend = columnIndex + 1;
      while (dividend > 0) {
        const remainder = (dividend - 1) % 26;
        column = String.fromCharCode(65 + remainder) + column;
        dividend = Math.floor((dividend - 1) / 26);
      }

      return {
        range: `PRACTICA_ESCENARIO!${column}${rowIndex + 1}`,
        values: [[value ?? ""]],
      };
    });

    const sheetsResponse = await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId,
      resource: {
        valueInputOption: "RAW",
        data,
      },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Campos actualizados correctamente", status: true });
    }

    return res.status(400).json({
      error: "Error al actualizar los campos",
      status: false,
    });
  } catch (error) {
    console.error("Error actualizando campos de práctica:", error);
    return res.status(400).json({
      error: error.message || "Error en la conexión",
      status: false,
    });
  }
});

//Función para actualizar los datos de la práctica de la hoja de cálculo de Docencia y Servicio
router.post("/updatePractice", async (req, res) => {
  try {
    const { updateData, id, sheetName } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const lastColumn = {
      ASIGNATURAS: "K",
      PRACTICAS: "K",
      PRACTICA_ESCENARIO: "R",
      PRACTICA_ESCENARIO_GRUPO: "M",
      ANEXOS_TEC: "AO",
      ESQUEMAS: "T",
      HORARIOS: "S",
      RESUMEN_ASIGNATURAS: "L",
    }[sheetName] || "O";
    const range = `${sheetName}!A1:${lastColumn}1000`;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;

    // Encontrar la fila correspondiente al ID
    const rowIndex = currentValues.findIndex((row) => row[0] == id);
    if (rowIndex === -1) {
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    if (
      sheetName === "ANEXOS_TEC" &&
      /^(aprobado|aprobada|si|sí|true)$/i.test(String(currentValues[rowIndex][40] || "").trim())
    ) {
      return res.status(423).json({
        error: "El anexo técnico ya fue aprobado y no puede modificarse",
        status: false,
      });
    }

    // Actualizar la fila
    const updatedRange = `${sheetName}!A${rowIndex + 1}:${lastColumn}${rowIndex + 1}`;
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [updateData] },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      return res
        .status(200)
        .json({ success: "Solicitud actualizada correctamente", status: true });
    } else {
      return res
        .status(400)
        .json({ error: "Error al actualizar la solicitud", status: false });
    }
  } catch (error) {
    console.error("Error en la conexión:", error);
    return res
      .status(400)
      .json({ error: "Error en la conexión", status: false });
  }
});

//Función para eliminar los datos de la práctica de la hoja de cálculo de Docencia y Servicio
router.post("/deletePractice", async (req, res) => {
  try {
    const { id, sheetName } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = `${sheetName}!A1:Q1000`; // Rango de la hoja donde buscar
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    console.log("Intentando eliminar el ID:", id);

    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    const currentValues = responseSheet.data.values;

    // Buscar el índice de la fila por el ID
    const rowIndex = currentValues.findIndex((row) => row[0] == id);
    if (rowIndex === -1) {
      console.error("ID no encontrado:", id);
      return res.status(404).json({ error: "ID no encontrado", status: false });
    }

    // Actualizar la fila con valores vacíos (efecto de eliminación)
    const updatedRange = `${sheetName}!A${rowIndex + 1}:I${rowIndex + 1}`;
    const updateResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: [[""]] }, // Rellenar la fila con valores vacíos
      key: process.env.key,
    });

    if (updateResponse.status === 200) {
      console.log(
        "Fila eliminada (rellenada con valores vacíos) correctamente",
      );
      res
        .status(200)
        .json({ success: "Solicitud eliminada correctamente", status: true });
    } else {
      console.error("Error al eliminar la solicitud");
      res
        .status(400)
        .json({ error: "Error al eliminar la solicitud", status: false });
    }
  } catch (error) {
    console.error("Error al eliminar la solicitud:", error);
    res
      .status(400)
      .json({ error: "Error al eliminar la solicitud", status: false });
  }
});

//Función para obtener los datos de la hoja de cálculo de Docencia y Servicio
router.post("/getPractices", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y"; // ID de tu hoja
    const range = "SOLICITUD_PRACT!A1:I1000"; // Rango donde están almacenadas las prácticas

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    res.json({
      status: true,
      data: sheetValuesToObject(response.data.values), // Convierte los valores de la hoja en objetos
    });
  } catch (error) {
    console.log("Error en la solicitud:", error);
    res.json({
      status: false,
      error: "Error en la solicitud",
    });
  }
});

//Función para obtener los escenarios de práctica de la hoja ESC_PRACTICA
router.post("/getInstituciones", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "ESC_PRACTICA!A1:T1000"; // Columnas A (id), B (nombre), C (tipología), D (código), E (fecha_inicio), F (fecha_fin)

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    // Debug: mostrar qué datos están llegando de la hoja
    console.log("=== DEBUG ESC_PRACTICA BACKEND ===");
    console.log("Headers raw (primera fila):", response.data.values[0]);
    console.log("Segunda fila ejemplo:", response.data.values[1]);
    console.log(
      "Headers normalizados:",
      response.data.values[0]?.map((h) => h.toLowerCase().trim()),
    );

    const processedData = sheetValuesToObject(response.data.values);
    console.log("Primer objeto procesado:", processedData[0]);
    console.log("Campos disponibles:", Object.keys(processedData[0] || {}));
    console.log("==================================");

    res.json({
      status: true,
      data: processedData,
    });
  } catch (error) {
    console.log("Error al obtener escenarios de práctica:", error);
    res.json({
      status: false,
      error: "Error al obtener escenarios de práctica",
    });
  }
});

//Función para enviar documentos de escenario a la hoja ANEXOS_ESC
router.post("/sendDocEscenario", async (req, res) => {
  try {
    const { insertData, sheetName } = req.body;
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = sheetName;
    const sheets = google.sheets({ version: "v4", auth: jwtClient });

    // Obtener los datos actuales para calcular la siguiente fila disponible
    const responseSheet = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });
    const currentValues = responseSheet.data.values;
    const nextRow = currentValues ? currentValues.length + 1 : 1;
    const updatedRange = `${range}!A${nextRow}`;

    // Insertar los datos en la siguiente fila
    const sheetsResponse = await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: updatedRange,
      valueInputOption: "RAW",
      resource: { values: insertData },
      key: process.env.key,
    });

    if (sheetsResponse.status === 200) {
      console.log("Documento de escenario guardado correctamente");
      return res
        .status(200)
        .json({
          success: "Documento de escenario guardado correctamente",
          status: true,
        });
    } else {
      return res
        .status(400)
        .json({
          error: "Error al guardar el documento de escenario",
          status: false,
        });
    }
  } catch (error) {
    console.error("Error al enviar documento de escenario:", error);
    return res
      .status(400)
      .json({ error: "Error al enviar documento de escenario", status: false });
  }
});

//Función para obtener los documentos de escenario de la hoja ANEXOS_ESC
router.post("/getDocEscenarios", async (req, res) => {
  try {
    const sheets = google.sheets({ version: "v4", auth: jwtClient });
    const spreadsheetId = "1hPcfadtsMrTOQmH-fDqk4d1pPDxYPbZ712Xv4ppEg3Y";
    const range = "ANEXOS_ESC!A1:I1000"; // Columnas A-I (id, id_programa, id_escenario, institucion, url, tipologia, codigo, fecha_inicio, fecha_fin)

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range,
      key: process.env.key,
    });

    res.json({
      status: true,
      data: sheetValuesToObject(response.data.values),
    });
  } catch (error) {
    console.log("Error al obtener documentos de escenario:", error);
    res.json({
      status: false,
      error: "Error al obtener documentos de escenario",
    });
  }
});

app.use(express.json());
app.use(bodyParser.json());
app.use(cors());
app.use(router);

// Servir archivos estáticos desde la carpeta 'uploads'
app.use("/uploads", express.static(path.join(__dirname, "uploads")));

app.listen(PORT, () => {
  console.log(`Servidor backend escuchando en el puerto ${PORT}`);
});
