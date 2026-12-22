const { execFileSync } = require("child_process");
const fs = require("fs");
const path = require("path");

module.exports.runtime = {
  handler: async function ({
    mode = "summary",
    month,
    dataSource = "demo",
    data_source
  }) {
    try {
      const projectDir = path.resolve(__dirname, "..");
      const pythonBin = process.env.FINANCE_PYTHON || "python";

      const scriptPath = path.join(
        projectDir,
        "engine",
        "finance_engine.py"
      );

      // Support both parameter naming conventions
      const selectedDataSource = data_source ?? dataSource;

      const allowedModes = [
        "summary",
        "bookings",
        "recurring",
        "forecast",
        "goals",
        "planned"
      ];

      if (!allowedModes.includes(mode)) {
        return "Error: Invalid analysis mode.";
      }

      if (!["real", "demo"].includes(selectedDataSource)) {
        return "Error: Data source must be 'real' or 'demo'.";
      }

      if (!fs.existsSync(scriptPath)) {
        return "Error: finance_engine.py was not found.";
      }

      const dataFolder = path.join(projectDir, "data");

      const excelFile =
        selectedDataSource === "demo"
          ? "demo_finances_english.xlsx"
          : "finances.xlsx";

      const databaseFile =
        selectedDataSource === "demo"
          ? "demo_finance_history.db"
          : "finance_history.db";

      const excelPath = path.join(dataFolder, excelFile);
      const databasePath = path.join(dataFolder, databaseFile);

      if (!fs.existsSync(excelPath)) {
        return `Error: ${excelFile} was not found in the data folder.`;
      }

      const args = [
        "-u",
        scriptPath,
        "--mode",
        mode
      ];

      if (month && String(month).trim()) {
        const requestedMonth = String(month).trim();

        if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(requestedMonth)) {
          return "Error: Please provide the month in YYYY-MM format.";
        }

        args.push("--month", requestedMonth);
      }

      const output = execFileSync(
        pythonBin,
        args,
        {
          cwd: projectDir,
          encoding: "utf8",
          timeout: 60000,
          maxBuffer: 1024 * 1024,
          windowsHide: true,
          env: {
            ...process.env,
            PYTHONUTF8: "1",
            FINANCE_EXCEL_PATH: excelPath,
            FINANCE_DB_PATH: databasePath
          }
        }
      );

      return output.trim();

    } catch (error) {
      return JSON.stringify({
        status: "error",
        message: "An error occurred during local financial analysis.",
        details: error.stderr
          ? error.stderr.toString().slice(0, 2000)
          : error.message
      });
    }
  }
};