const { getGraphUsers } = require("../../shared/graph");

module.exports = async function users(context) {
  if (!context.req.headers["x-ms-client-principal"]) {
    context.res = {
      status: 401,
      body: { error: "Microsoft authentication is required." },
    };
    return;
  }

  try {
    const graphUsers = await getGraphUsers();
    context.res = {
      status: 200,
      headers: {
        "Content-Type": "application/json",
        "Cache-Control": "no-store",
      },
      body: { users: graphUsers },
    };
  } catch (error) {
    context.log.error(error.message);
    context.res = {
      status: 500,
      body: { error: "Could not sync users from Microsoft Entra ID." },
    };
  }
};
