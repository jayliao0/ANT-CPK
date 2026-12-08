import { tableHeaders, TableRow } from "../data";

export function generateDemoLteData(): {
  rows: TableRow[];
  headers: string[];
} {
  const headers = tableHeaders.filter((h) => !h.startsWith("QSPR_"));
  const dutCount = 30;

  const minRow: TableRow = { SN: "MIN", Time: "" };
  const maxRow: TableRow = { SN: "MAX", Time: "" };

  // Set limits for headers
  headers.forEach((h) => {
    if (h === "SN" || h === "Time") return;
    const lower = h.toLowerCase();
    if (lower.includes("tx")) {
      // 23dBm Tx typical limits: 21.0 ~ 25.0
      minRow[h] = "21.0";
      maxRow[h] = "25.0";
    } else if (lower.includes("rx")) {
      if (lower.includes("-80")) {
        minRow[h] = "-85.0";
        maxRow[h] = "-75.0";
      } else if (lower.includes("-75")) {
        minRow[h] = "-80.0";
        maxRow[h] = "-70.0";
      } else if (lower.includes("-85")) {
        minRow[h] = "-90.0";
        maxRow[h] = "-80.0";
      } else {
        minRow[h] = "-85.0";
        maxRow[h] = "-75.0";
      }
    } else {
      minRow[h] = "0.0";
      maxRow[h] = "30.0";
    }
  });

  const sampleRows: TableRow[] = [];
  for (let i = 1; i <= dutCount; i++) {
    const dutSn = `DUT_${String(i).padStart(4, "0")}`;
    const baseDate = i <= 10 ? "2026-09-08" : i <= 20 ? "2026-09-09" : "2026-09-10";
    const totalMins = 9 * 60 + ((i - 1) % 10) * 18;
    const dateStr = `${baseDate} ${String(Math.floor(totalMins / 60)).padStart(2, "0")}:${String(totalMins % 60).padStart(2, "0")}`;
    const row: TableRow = { 
      SN: dutSn,
      Time: dateStr,
    };

    headers.forEach((h) => {
      if (h === "SN" || h === "Time") return;
      const lower = h.toLowerCase();
      let center = 23.0;
      let std = 0.22;

      if (lower.includes("tx")) {
        center = 23.0 + (Math.random() * 0.2 - 0.1);
        std = 0.28;
      } else if (lower.includes("rx")) {
        if (lower.includes("-80")) center = -80.0;
        else if (lower.includes("-75")) center = -75.0;
        else if (lower.includes("-85")) center = -85.0;
        std = 0.45;
      }

      // Box-Muller normal distribution random number
      const u1 = Math.max(Math.random(), 0.0001);
      const u2 = Math.random();
      const z0 = Math.sqrt(-2.0 * Math.log(u1)) * Math.cos(2.0 * Math.PI * u2);
      const val = center + z0 * std;

      row[h] = val.toFixed(2);
    });

    sampleRows.push(row);
  }

  // Add 2 re-test rows (same SN with newer timestamps) to demonstrate "相同 SN 只取最新"
  const retestDut3: TableRow = {
    ...sampleRows[2], // DUT_0003
    Time: "2026-09-08 15:42",
  };
  headers.forEach(h => {
    if (h !== "SN" && h !== "Time" && retestDut3[h]) {
      retestDut3[h] = (parseFloat(retestDut3[h]) + 0.15).toFixed(2);
    }
  });
  sampleRows.push(retestDut3);

  const retestDut7: TableRow = {
    ...sampleRows[6], // DUT_0007
    Time: "2026-09-09 16:18",
  };
  headers.forEach(h => {
    if (h !== "SN" && h !== "Time" && retestDut7[h]) {
      retestDut7[h] = (parseFloat(retestDut7[h]) + 0.2).toFixed(2);
    }
  });
  sampleRows.push(retestDut7);

  return {
    rows: [maxRow, minRow, ...sampleRows],
    headers,
  };
}

export function generateDemoWifiData(): {
  rows: TableRow[];
  headers: string[];
} {
  const headers = tableHeaders.filter((h) => {
    if (h === "SN" || h === "Time") return true;
    const lower = h.toLowerCase();
    return (lower.includes("wifi") || lower.includes("bt")) && !lower.includes("per") && !lower.includes("ber");
  });
  const dutCount = 30;

  const minRow: TableRow = { SN: "MIN", Time: "" };
  const maxRow: TableRow = { SN: "MAX", Time: "" };

  headers.forEach((h) => {
    if (h === "SN" || h === "Time") return;
    const lower = h.toLowerCase();
    if (lower.includes("tx")) {
      if (lower.includes("10.0")) {
        minRow[h] = "8.0";
        maxRow[h] = "12.0";
      } else if (lower.includes("13.0")) {
        minRow[h] = "11.0";
        maxRow[h] = "15.0";
      } else if (lower.includes("15.0")) {
        minRow[h] = "13.0";
        maxRow[h] = "17.0";
      } else {
        minRow[h] = "8.0";
        maxRow[h] = "16.0";
      }
    } else if (lower.includes("rx")) {
      if (lower.includes("-70")) {
        minRow[h] = "-75.0";
        maxRow[h] = "-65.0";
      } else if (lower.includes("-80")) {
        minRow[h] = "-85.0";
        maxRow[h] = "-75.0";
      } else if (lower.includes("-90")) {
        minRow[h] = "-95.0";
        maxRow[h] = "-85.0";
      } else if (lower.includes("-87")) {
        minRow[h] = "-92.0";
        maxRow[h] = "-82.0";
      } else if (lower.includes("-65")) {
        minRow[h] = "-70.0";
        maxRow[h] = "-60.0";
      } else {
        minRow[h] = "-90.0";
        maxRow[h] = "-60.0";
      }
    } else {
      minRow[h] = "0.0";
      maxRow[h] = "20.0";
    }
  });

  const sampleRows: TableRow[] = [];
  for (let i = 1; i <= dutCount; i++) {
    const dutSn = `WIFI_DUT_${String(i).padStart(4, "0")}`;
    const baseDate = i <= 10 ? "2026-09-08" : i <= 20 ? "2026-09-09" : "2026-09-10";
    const totalMins = 9 * 60 + ((i - 1) % 10) * 18;
    const dateStr = `${baseDate} ${String(Math.floor(totalMins / 60)).padStart(2, "0")}:${String(totalMins % 60).padStart(2, "0")}`;
    const row: TableRow = { 
      SN: dutSn,
      Time: dateStr,
    };

    headers.forEach((h) => {
      if (h === "SN" || h === "Time") return;
      const lower = h.toLowerCase();
      let center = 12.0;
      let std = 0.25;

      if (lower.includes("tx")) {
        if (lower.includes("10.0")) center = 10.1;
        else if (lower.includes("13.0")) center = 13.05;
        else if (lower.includes("15.0")) center = 14.95;
        std = 0.22;
      } else if (lower.includes("rx")) {
        if (lower.includes("-70")) {
          center = -70.2;
          std = 0.55;
        } else if (lower.includes("-80")) {
          center = -80.1;
          std = 0.55;
        } else if (lower.includes("-90")) {
          center = -90.3;
          std = 0.6;
        } else if (lower.includes("-87")) {
          center = -87.1;
          std = 0.55;
        } else if (lower.includes("-65")) {
          center = -65.2;
          std = 0.5;
        } else {
          center = -75.0;
          std = 0.5;
        }
      }

      const u1 = Math.max(Math.random(), 0.0001);
      const u2 = Math.random();
      const z0 = Math.sqrt(-2.0 * Math.log(u1)) * Math.cos(2.0 * Math.PI * u2);
      const val = center + z0 * std;

      row[h] = val.toFixed(2);
    });

    sampleRows.push(row);
  }

  // Add 2 re-test rows (same SN with newer timestamps) to demonstrate "相同 SN 只取最新"
  const retestWifi2: TableRow = {
    ...sampleRows[1], // WIFI_DUT_0002
    Time: "2026-09-08 15:25",
  };
  headers.forEach(h => {
    if (h !== "SN" && h !== "Time" && retestWifi2[h]) {
      retestWifi2[h] = (parseFloat(retestWifi2[h]) + 0.1).toFixed(2);
    }
  });
  sampleRows.push(retestWifi2);

  const retestWifi6: TableRow = {
    ...sampleRows[5], // WIFI_DUT_0006
    Time: "2026-09-09 16:40",
  };
  headers.forEach(h => {
    if (h !== "SN" && h !== "Time" && retestWifi6[h]) {
      retestWifi6[h] = (parseFloat(retestWifi6[h]) + 0.15).toFixed(2);
    }
  });
  sampleRows.push(retestWifi6);

  return {
    rows: [maxRow, minRow, ...sampleRows],
    headers,
  };
}
