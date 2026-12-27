module.exports = async function health(context) {
  context.res = {
    status: 200,
    headers: {
      "Content-Type": "application/json",
      "Cache-Control": "no-store",
    },
    body: {
      status: "ok",
      service: "SigSync Microsoft 365 API",
    },
  };
};
