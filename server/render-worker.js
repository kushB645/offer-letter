import { parentPort, workerData } from "node:worker_threads";
import { renderOfferDocx } from "./documents.js";

const preparedTemplate = { buffer: Buffer.from(workerData.templateBuffer) };

try {
  for (const job of workerData.jobs) {
    await renderOfferDocx(preparedTemplate, job.outputPath, job.context);
    parentPort.postMessage({ completed: true });
  }
} catch (error) {
  parentPort.postMessage({ error: error.message || "Offer letter DOCX preparation failed." });
}
