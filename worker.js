
import * as XLSX from "xlsx";

const FOLDER_URL = "https://disk.yandex.ru/d/cUVS7Ybe92kbqA";
const GROUP = "25-СР-12";

async function readLatestExcel() {
  const api = new URL("https://cloud-api.yandex.net/v1/disk/public/resources");
  api.searchParams.set("public_key", FOLDER_URL);
  api.searchParams.set("limit", "100");

  const listing = await fetch(api);
  if (!listing.ok) throw new Error("Не удалось получить список файлов");

  const data = await listing.json();

  const files = (data._embedded?.items || [])
    .filter(f => f.type === "file" && f.name.toLowerCase().endsWith(".xlsx"))
    .sort((a, b) => new Date(b.modified) - new Date(a.modified));

  if (!files.length) throw new Error("Excel-файлы не найдены");

  const latest = files[0];

  const downloadApi = new URL(
    "https://cloud-api.yandex.net/v1/disk/public/resources/download"
  );
  downloadApi.searchParams.set("public_key", FOLDER_URL);
  downloadApi.searchParams.set("path", latest.path);

  const downloadResponse = await fetch(downloadApi);
  if (!downloadResponse.ok) throw new Error("Не удалось получить ссылку на Excel");

  const downloadData = await downloadResponse.json();
  const excelResponse = await fetch(downloadData.href);

  if (!excelResponse.ok) throw new Error("Не удалось скачать Excel");

  const buffer = await excelResponse.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });

  const changes = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      defval: ""
    });

    for (const row of rows) {
      if (String(row[2]).trim() !== GROUP) continue;

      let date = row[0];

      if (typeof date === "number") {
        const parsed = XLSX.SSF.parse_date_code(date);
        if (parsed) {
          date = `${String(parsed.d).padStart(2, "0")}.${String(parsed.m).padStart(2, "0")}.${parsed.y}`;
        }
      }

      changes.push({
        date: String(date),
        group: String(row[2]),
        lesson: String(row[3]),
        oldSubject: String(row[4]),
        oldTeacher: String(row[5]),
        newSubject: String(row[6]),
        newTeacher: String(row[7])
      });
    }
  }

  return {
    status: "success",
    group: GROUP,
    file: latest.name,
    modified: latest.modified,
    changesFound: changes.length,
    changes
  };
}

export default {
  async fetch(request) {
    const url = new URL(request.url);

    if (url.pathname === "/") {
      return Response.json({
        service: "Smart Schedule",
        status: "online",
        group: GROUP
      });
    }

    if (url.pathname === "/schedule" || url.pathname === "/check") {
      try {
        const result = await readLatestExcel();
        return Response.json(result, {
          headers: { "Cache-Control": "no-store" }
        });
      } catch (error) {
        return Response.json({
          status: "error",
          message: error.message
        }, { status: 500 });
      }
    }

    return new Response("Not found", { status: 404 });
  },

  async scheduled(event, env, ctx) {
    ctx.waitUntil(
      readLatestExcel().then(result => {
        console.log("Проверка расписания:", result.changesFound);
      }).catch(error => {
        console.error("Ошибка проверки:", error);
      })
    );
  }
};
