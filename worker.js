
import * as XLSX from "xlsx";

const FOLDER_URL = "https://disk.yandex.ru/d/cUVS7Ybe92kbqA";

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    if (url.pathname === "/") {
      return Response.json({
        service: "Smart Schedule",
        status: "online",
        group: "25-СР-12"
      });
    }

    if (url.pathname === "/check") {
      try {
        const api = new URL(
          "https://cloud-api.yandex.net/v1/disk/public/resources"
        );
        api.searchParams.set("public_key", FOLDER_URL);
        api.searchParams.set("limit", "100");

        const listing = await fetch(api);
        if (!listing.ok) {
          throw new Error("Ошибка получения списка файлов: " + listing.status);
        }

        const data = await listing.json();
        const files = (data._embedded?.items || [])
          .filter(f => f.type === "file" &&
            f.name.toLowerCase().endsWith(".xlsx"))
          .sort((a, b) =>
            new Date(b.modified) - new Date(a.modified)
          );

        if (!files.length) {
          throw new Error("Excel-файлы не найдены");
        }

        const latest = files[0];

        const downloadApi = new URL(
          "https://cloud-api.yandex.net/v1/disk/public/resources/download"
        );
        downloadApi.searchParams.set("public_key", FOLDER_URL);
        downloadApi.searchParams.set("path", latest.path);

        const downloadResponse = await fetch(downloadApi);
        if (!downloadResponse.ok) {
          throw new Error("Ошибка получения ссылки на Excel");
        }

        const downloadData = await downloadResponse.json();
        const excelResponse = await fetch(downloadData.href);

        if (!excelResponse.ok) {
          throw new Error("Ошибка скачивания Excel");
        }

        const buffer = await excelResponse.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: "array" });

        const preview = {};

        for (const sheetName of workbook.SheetNames) {
          const sheet = workbook.Sheets[sheetName];
          preview[sheetName] = XLSX.utils.sheet_to_json(
            sheet,
            { header: 1, defval: "" }
          ).slice(0, 40);
        }

        return Response.json({
          status: "excel_read",
          file: latest.name,
          modified: latest.modified,
          sheets: workbook.SheetNames,
          preview
        });
      } catch (error) {
        return Response.json({
          status: "error",
          message: error.message
        }, { status: 500 });
      }
    }

    return new Response("Not found", { status: 404 });
  }
};
