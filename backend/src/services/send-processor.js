const { sleep } = require("../utils/sleep");

function createSendProcessor({ smsClient, sessionStore }) {
  const ratePerSecond = 10;
  const batchSize = 100;

  async function processBatch(session, senderId, templateId, batch) {
    const results = [];
    for (let index = 0; index < batch.length; index += 1) {
      const job = batch[index];
      if (job.validationError) {
        results.push({
          rowNumber: job.rowNumber,
          mobile: job.mobile || "",
          status: "Failed",
          apiResponse: "",
          errorMessage: job.validationError
        });
        continue;
      }

      try {
        const response = await smsClient.sendSms({
          username: session.username,
          apiKey: session.apiKey,
          mobile: job.mobile,
          senderId,
          message: job.message,
          templateId
        });

        results.push({
          rowNumber: job.rowNumber,
          mobile: job.mobile,
          status: "Success",
          apiResponse: JSON.stringify(response),
          errorMessage: ""
        });
      } catch (error) {
        results.push({
          rowNumber: job.rowNumber,
          mobile: job.mobile,
          status: "Failed",
          apiResponse: "",
          errorMessage: error.message || "SMS send failed"
        });
      }

      if ((index + 1) % ratePerSecond === 0 && index < batch.length - 1) {
        await sleep(1000);
      }
    }

    return results;
  }

  return {
    async sendJobs({ sessionId, senderId, templateId, jobs }) {
      const session = await sessionStore.get(sessionId);
      if (!session) {
        throw new Error("Session not found");
      }

      const results = [];
      for (let offset = 0; offset < jobs.length; offset += batchSize) {
        const batch = jobs.slice(offset, offset + batchSize);
        const batchResults = await processBatch(session, senderId, templateId, batch);
        results.push(...batchResults);
      }

      const successCount = results.filter((item) => item.status === "Success").length;
      const failureCount = results.length - successCount;
      const nextCredits = Math.max(0, Number(session.credits || 0) - successCount);
      await sessionStore.update(sessionId, { credits: nextCredits });

      return {
        processed: results.length,
        successCount,
        failureCount,
        results
      };
    }
  };
}

module.exports = { createSendProcessor };
