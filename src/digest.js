const cron = require("node-cron");
const { CardFactory, BotFrameworkAdapter } = require("botbuilder");
const db = require("./db");

const BEAT_LABEL = {
  politics: "🟣 Politics", tech: "🔵 Tech", culture: "🌸 Culture",
  economy: "🟡 Economy",  health: "🩵 Health", general: "⬜ General",
};
const beatLabel = (beat = "General") => BEAT_LABEL[(beat || "General").toLowerCase()] ?? "⬜ General";

async function sendDigest(adapter) {
  const channelId  = process.env.TEAMS_CHANNEL_ID;
  const serviceUrl = process.env.TEAMS_SERVICE_URL ?? "https://smba.trafficmanager.net/emea/";
  const appId      = process.env.BOT_ID || process.env.MicrosoftAppId;

  if (!channelId) { console.warn("[digest] TEAMS_CHANNEL_ID not set — skipping."); return; }

  let upcoming;
  try { upcoming = await db.getUpcoming(7); }
  catch (err) { console.error("[digest] DB error:", err); return; }

  if (upcoming.length === 0) { console.log("[digest] Nothing scheduled — skipping."); return; }

  const byDate = {};
  for (const s of upcoming) { if (!byDate[s.publish_date]) byDate[s.publish_date] = []; byDate[s.publish_date].push(s); }

  const dateBlocks = Object.entries(byDate).flatMap(([dateStr, items]) => {
    const label = new Date(dateStr + "T12:00:00Z").toLocaleDateString("en-GB", { weekday: "short", month: "short", day: "numeric" });
    return [
      { type: "TextBlock", text: `**${label}**`, weight: "Bolder", size: "Small", color: "Accent", separator: true },
      ...items.map(s => ({ type: "TextBlock", text: `${beatLabel(s.beat)}  •  **${s.author}** — ${s.title}`, wrap: true, size: "Small" })),
    ];
  });

  const card = CardFactory.adaptiveCard({
    type: "AdaptiveCard", version: "1.5",
    body: [
      { type: "TextBlock", text: "☀️ Good morning — here's what's publishing this week", weight: "Bolder", size: "Medium" },
      { type: "TextBlock", text: `${upcoming.length} piece(s) across ${Object.keys(byDate).length} day(s)`, isSubtle: true, size: "Small" },
      ...dateBlocks,
    ],
  });

  const ref = {
    bot: { id: appId, name: "Newsroom Schedule Bot" },
    channelId: "msteams",
    conversation: { id: channelId, isGroup: true, conversationType: "channel" },
    serviceUrl,
  };

  try {
    await adapter.continueConversation(ref, async (ctx) => { await ctx.sendActivity({ attachments: [card] }); });
    console.log(`[digest] Sent for ${upcoming.length} item(s).`);
  } catch (err) { console.error("[digest] Send failed:", err); }
}

function startDigestCron(adapter) {
  cron.schedule("0 8 * * 1-5", () => {
    console.log("[digest] Firing morning digest…");
    sendDigest(adapter).catch(console.error);
  });
  console.log("[digest] Scheduled Mon–Fri 08:00.");
}

module.exports = { startDigestCron, sendDigest };
