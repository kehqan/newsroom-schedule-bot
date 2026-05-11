// Load standard .env first, then .localConfigs (Teams Toolkit local dev overlay)
require("dotenv").config();
require("dotenv").config({ path: ".localConfigs", override: false });

const { BotFrameworkAdapter } = require("botbuilder");
const { NewsroomScheduleBot }  = require("./bot");
const { startDigestCron }      = require("./digest");
const restify                  = require("restify");

// Support both Teams Toolkit naming (BOT_ID / BOT_PASSWORD)
// and standard Bot Framework naming (MicrosoftAppId / MicrosoftAppPassword)
const appId       = process.env.BOT_ID            || process.env.MicrosoftAppId;
const appPassword = process.env.BOT_PASSWORD       || process.env.SECRET_BOT_PASSWORD || process.env.MicrosoftAppPassword;

if (!appId || !appPassword) {
  console.warn("[index] WARNING: Bot credentials not found. Check .env or .localConfigs.");
}

const adapter = new BotFrameworkAdapter({ appId, appPassword });

adapter.onTurnError = async (context, error) => {
  console.error("[onTurnError]", error);
  await context.sendActivity("Something went wrong. Please try again.");
};

const bot    = new NewsroomScheduleBot();
const server = restify.createServer();
server.use(restify.plugins.bodyParser());

server.post("/api/messages", async (req, res) => {
  await adapter.processActivity(req, res, async (context) => {
    await bot.run(context);
  });
});

server.get("/health", (_req, res) => { res.send(200, { status: "ok" }); });

const PORT = process.env.PORT || 3978;
server.listen(PORT, () => {
  console.log(`Newsroom Schedule Bot running on port ${PORT}`);
  startDigestCron(adapter);
});
