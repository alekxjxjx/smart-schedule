
import * as XLSX from "xlsx";

const FOLDER_URL = "https://disk.yandex.ru/d/cUVS7Ybe92kbqA";
const GROUP = "25-СР-12";

async function readLatestExcel() {
  const api = new URL(
    "https://cloud-api.yandex.net/v1/disk/public/resources"
  );
  api.searchParams.set("public_key", FOLDER_URL);
  api.searchParams.set("limit", "100");
  api.searchParams.set("sort", "-modified");

  const listing = await fetch(api);
  if (!listing.ok) throw new Error("Ошибка списка файлов: " + listing.status);

  const data = await listing.json();
  const files = (data._embedded?.items || [])
    .filter(f => f.type === "file" && /\.xlsx$/i.test(f.name))
    .sort((a, b) => new Date(b.modified) - new Date(a.modified));

  if (!files.length) throw new Error("Excel-файлы не найдены");

  const latest = files[0];

  const downloadApi = new URL(
    "https://cloud-api.yandex.net/v1/disk/public/resources/download"
  );
  downloadApi.searchParams.set("public_key", FOLDER_URL);
  downloadApi.searchParams.set("path", latest.path);

  const linkResponse = await fetch(downloadApi);
  if (!linkResponse.ok) throw new Error("Не удалось получить ссылку");

  const linkData = await linkResponse.json();
  const excelResponse = await fetch(linkData.href);
  if (!excelResponse.ok) throw new Error("Не удалось скачать Excel");

  const buffer = await excelResponse.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });

  const sheets = {};
  const groupRows = {};

  for (const name of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(
      workbook.Sheets[name],
      { header: 1, defval: "" }
    );

    sheets[name] = rows.slice(0, 40);

    groupRows[name] = rows.filter(row =>
      row.some(cell =>
        String(cell).toUpperCase().includes(GROUP)
      )
    );
  }

  return {
    file: latest.name,
    modified: latest.modified,
    sheets,
    groupRows
  };
}

export default {
  async fetch(request) {
    const url = new URL(request.url);

    try {
      if (url.pathname === "/") {
        return Response.json({
          service: "Smart Schedule",
          status: "online",
          group: GROUP
        });
      }

      if (url.pathname === "/check" || url.pathname === "/schedule") {
        const result = await readLatestExcel();

        if (url.pathname === "/schedule") {
          return Response.json({
            status: "success",
            group: GROUP,
            file: result.file,
            modified: result.modified,
            changesFound: Object.values(result.groupRows)
              .reduce((sum, rows) => sum + rows.length, 0),
            groupRows: result.groupRows
          });
        }

        return Response.json({
          status: "excel_read",
          file: result.file,
          modified: result.modified,
          sheets: result.sheets,
          preview: result.sheets
        });
      }

      return new Response("Not found", { status: 404 });

    } catch (error) {
      return Response.json({
        status: "error",
        message: error.message
      }, { status: 500 });
    }
  },

  async scheduled(event, env, ctx) {
    ctx.waitUntil(
      readLatestExcel()
        .then(result => console.log(
          "Smart Schedule checked:",
          result.file,
          result.modified
        ))
        .catch(error => console.error("Schedule check failed:", error))
    );
  }
};
