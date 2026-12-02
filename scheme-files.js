(() => {
  "use strict";

  const maximumSide = 2600;
  const maximumFileBytes = 128 * 1024 * 1024;
  const maximumEncodedBytes = 128 * 1024 * 1024;
  let pdfEngine;

  class SchemeError extends Error {}

  function base64Bytes(value) {
    return Uint8Array.from(atob(value), character => character.charCodeAt(0));
  }

  async function unpackPdfPart(id) {
    const data = base64Bytes(document.getElementById(id).textContent.trim());
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate"));
    return new Response(stream).text();
  }

  function getPdfEngine() {
    if (!pdfEngine) {
      pdfEngine = (async () => {
        const [main, worker, packedResources] = await Promise.all([
          unpackPdfPart("pto-pdf-main"),
          unpackPdfPart("pto-pdf-worker"),
          unpackPdfPart("pto-pdf-resources"),
        ]);
        const resources = JSON.parse(packedResources);
        const mainUrl = URL.createObjectURL(new Blob([main], { type: "text/javascript" }));
        let pdfjs;
        try {
          pdfjs = await import(mainUrl);
        } finally {
          URL.revokeObjectURL(mainUrl);
        }

        // PDF.js falls back to importing this same in-memory module on the main thread.
        pdfjs.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([worker], { type: "text/javascript" }));

        class OfflinePdfData {
          async fetch({ kind, filename }) {
            const directory = resources[kind];
            if (!directory || !Object.hasOwn(directory, filename)) {
              throw new Error("Нет встроенного ресурса PDF: " + filename);
            }
            return base64Bytes(directory[filename]);
          }
        }

        return { pdfjs, OfflinePdfData };
      })().catch(() => {
        pdfEngine = null;
        throw new SchemeError("Не удалось запустить просмотр PDF. Обновите Microsoft Edge или Google Chrome и повторите.");
      });
    }
    return pdfEngine;
  }

  async function withDeadline(operation, milliseconds, message, signal) {
    let timer;
    let abort;
    try {
      return await Promise.race([
        operation,
        new Promise((_, reject) => {
          abort = () => reject(signal.reason);
          if (signal?.aborted) abort();
          else signal?.addEventListener("abort", abort, { once: true });
          timer = setTimeout(() => reject(new SchemeError(message)), milliseconds);
        }),
      ]);
    } finally {
      clearTimeout(timer);
      signal?.removeEventListener("abort", abort);
    }
  }

  async function detectSchemeFormat(file) {
    const header = new Uint8Array(await file.slice(0, 1024).arrayBuffer());
    const text = new TextDecoder().decode(header);
    if (/%PDF-\d\.\d/.test(text)) return "application/pdf";
    if ([137, 80, 78, 71, 13, 10, 26, 10].every((value, index) => header[index] === value)) return "image/png";
    if (header[0] === 255 && header[1] === 216 && header[2] === 255) return "image/jpeg";
    if (text.startsWith("RIFF") && String.fromCharCode(...header.subarray(8, 12)) === "WEBP") return "image/webp";
    throw new SchemeError("Формат файла не распознан. Выберите PDF, PNG, JPG или WebP.");
  }

  function newCanvas(width, height) {
    if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) {
      throw new SchemeError("В файле указаны некорректные размеры чертежа.");
    }
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(width));
    canvas.height = Math.max(1, Math.round(height));
    return canvas;
  }

  function rasterPage(canvas, data) {
    if (!data.startsWith("data:image/")) throw new SchemeError("Не удалось сохранить изображение чертежа.");
    return { data, width: canvas.width, height: canvas.height };
  }

  async function loadImagePage(file, format) {
    let bitmap;
    let canvas;
    try {
      bitmap = await createImageBitmap(file);
      const scale = Math.min(1, maximumSide / Math.max(bitmap.width, bitmap.height));
      canvas = newCanvas(bitmap.width * scale, bitmap.height * scale);
      const context = canvas.getContext("2d");
      context.imageSmoothingQuality = "high";
      context.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
      const type = format === "image/jpeg" ? "image/jpeg" : "image/png";
      return rasterPage(canvas, canvas.toDataURL(type, 0.95));
    } catch (error) {
      if (error instanceof SchemeError) throw error;
      throw new SchemeError("Не удалось открыть изображение. Проверьте файл или пересохраните его в PNG или JPG.");
    } finally {
      bitmap?.close();
      if (canvas) canvas.width = canvas.height = 0;
    }
  }

  async function encodePdfCanvas(canvas, timeoutMessage, signal) {
    function encode(type, quality) {
      return new Promise((resolve, reject) => {
        canvas.toBlob(blob => {
          if (blob) resolve(blob);
          else reject(new SchemeError("Не удалось сохранить изображение чертежа."));
        }, type, quality);
      });
    }

    const [png, jpeg] = await withDeadline(Promise.all([
      encode("image/png"), encode("image/jpeg", 0.95),
    ]), 90_000, timeoutMessage, signal);
    // Compare the eventual data URL lengths and encode only the smaller image.
    const dataLength = blob => 4 * Math.ceil(blob.size / 3) + blob.type.length;
    const data = new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.addEventListener("load", () => resolve(reader.result), { once: true });
      reader.addEventListener("error", () => reject(reader.error), { once: true });
      reader.readAsDataURL(dataLength(png) <= dataLength(jpeg) ? png : jpeg);
    });
    return withDeadline(data, 90_000, timeoutMessage, signal);
  }

  async function renderPdfPage(pdf, number, signal) {
    const timeoutMessage = "Страница " + number + " обрабатывается слишком долго. Упростите PDF и повторите.";
    const page = await withDeadline(pdf.getPage(number), 90_000, timeoutMessage, signal);
    let canvas;
    try {
      const original = page.getViewport({ scale: 1 });
      const longSide = Math.max(original.width, original.height);
      if (!Number.isFinite(longSide) || longSide <= 0) {
        throw new SchemeError("На странице " + number + " указаны некорректные размеры чертежа.");
      }
      const viewport = page.getViewport({ scale: maximumSide / longSide });
      canvas = newCanvas(viewport.width, viewport.height);
      const rendering = page.render({ canvas, viewport, background: "#ffffff" });
      try {
        await withDeadline(rendering.promise, 90_000, timeoutMessage, signal);
      } catch (error) {
        rendering.cancel();
        throw error;
      }

      return rasterPage(canvas, await encodePdfCanvas(canvas, timeoutMessage, signal));
    } finally {
      if (canvas) canvas.width = canvas.height = 0;
      page.cleanup();
    }
  }

  function closePdfWorker(session) {
    const worker = session.worker;
    session.worker = null;
    worker?.destroy();
  }

  async function loadPdfPages(file, session) {
    const { signal } = session;
    const { pdfjs, OfflinePdfData } = await getPdfEngine();
    const data = new Uint8Array(await file.arrayBuffer());
    signal?.throwIfAborted();
    const worker = session.worker ??= new pdfjs.PDFWorker();
    let task;
    let pageNumber = 0;
    let reusable = false;
    try {
      task = pdfjs.getDocument({
        data,
        worker,
        BinaryDataFactory: OfflinePdfData,
        useWorkerFetch: false,
        disableWorkerRendering: true,
        stopAtErrors: true,
        enableXfa: false,
        canvasMaxAreaInBytes: 64 * 1024 * 1024,
      });
      const pdf = await withDeadline(task.promise, 60_000, "PDF слишком долго открывается. Пересохраните файл и повторите.", signal);
      if (!pdf.numPages) throw new SchemeError("В PDF не найдено страниц.");
      const pages = [];
      let totalEncodedBytes = 0;
      for (pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
        const page = await renderPdfPage(pdf, pageNumber, signal);
        totalEncodedBytes += page.data.length;
        if (totalEncodedBytes > maximumEncodedBytes) {
          throw new SchemeError("Изображения страниц PDF слишком велики. Уменьшите размер или разрешение PDF и повторите.");
        }
        pages.push(page);
      }
      reusable = true;
      return pages;
    } catch (error) {
      if (error instanceof SchemeError) throw error;
      if (error.name === "PasswordException") {
        throw new SchemeError("PDF защищён паролем. Откройте его в редакторе и сохраните доступную копию для приложения.");
      }
      const message = pageNumber ? "Не удалось прочитать страницу " + pageNumber + " PDF." : "Не удалось прочитать PDF.";
      throw new SchemeError(message + " Проверьте файл или пересохраните его.");
    } finally {
      // PDF.js closes the document task separately when the worker was provided by the caller.
      try {
        if (task) await withDeadline(task.destroy(), 1000, "Истекло время завершения обработки PDF.");
      } catch {
        reusable = false;
      }
      if (!reusable) closePdfWorker(session);
    }
  }

  async function readSchemeAttachment(file, session) {
    if (!file?.size) throw new SchemeError("Файл чертежа пуст.");
    if (file.size > maximumFileBytes) {
      throw new SchemeError("Файл чертежа больше 128 МБ. Уменьшите его размер и повторите.");
    }
    try {
      const format = await detectSchemeFormat(file);
      session.signal?.throwIfAborted();
      const pages = format === "application/pdf" ? await loadPdfPages(file, session) : [await loadImagePage(file, format)];
      return { name: file.name || "Аксонометрия", pages };
    } catch (error) {
      session.signal?.throwIfAborted();
      if (error instanceof SchemeError) throw error;
      throw new SchemeError("Не удалось прочитать файл чертежа. Выберите его заново.");
    }
  }

  function createSchemeLoader(signal) {
    const session = { signal, worker: null };
    return {
      load: file => readSchemeAttachment(file, session),
      close: () => closePdfWorker(session),
    };
  }

  async function loadSchemeAttachment(file) {
    const loader = createSchemeLoader();
    try {
      return await loader.load(file);
    } finally {
      loader.close();
    }
  }

  globalThis.createSchemeLoader = createSchemeLoader;
  globalThis.loadSchemeAttachment = loadSchemeAttachment;
})();
