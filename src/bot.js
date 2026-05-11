const { TeamsActivityHandler, CardFactory } = require("botbuilder");
const db = require("./db");

const BEAT_COLORS = {
  politics: { label: "🟣 Politics", accent: "#7B2FBE" },
  tech:     { label: "🔵 Tech",     accent: "#1565C0" },
  culture:  { label: "🌸 Culture",  accent: "#C2185B" },
  economy:  { label: "🟡 Economy",  accent: "#F57F17" },
  health:   { label: "🩵 Health",   accent: "#00796B" },
  general:  { label: "⬜ General",  accent: "#616161" },
};

function beatStyle(beat = "General") {
  return BEAT_COLORS[(beat || "General").toLowerCase()] ?? BEAT_COLORS.general;
}

function dbError(err) {
  console.error(err);
  return "⚠️ Something went wrong with the database. Please try again in a moment.";
}

class NewsroomScheduleBot extends TeamsActivityHandler {
  constructor() {
    super();

    this.onMessage(async (context, next) => {
      const text     = (context.activity.text ?? "").trim().replace(/<[^>]+>/g, "").trim();
      const sender   = context.activity.from.name;
      const senderId = context.activity.from.id;

      if (text.startsWith("/publish"))        await this.handlePublish(context, text, sender, senderId);
      else if (text.startsWith("/schedule"))  await this.handleSchedule(context);
      else if (text.startsWith("/my"))        await this.handleMy(context, sender);
      else if (text.startsWith("/conflicts")) await this.handleConflicts(context);
      else if (text.startsWith("/beat"))      await this.handleBeat(context, text.split(" ").slice(1).join(" ").trim());
      else if (text.startsWith("/setbeat"))   await this.handleSetBeat(context, text, senderId);
      else                                    await context.sendActivity({ attachments: [this.helpCard()] });

      await next();
    });

    this.onMembersAdded(async (context, next) => {
      for (const member of context.activity.membersAdded) {
        if (member.id !== context.activity.recipient.id) {
          await context.sendActivity({ attachments: [this.helpCard()] });
        }
      }
      await next();
    });
  }

  async handlePublish(context, text, sender, senderId) {
    const match = text.match(/\/publish\s+"([^"]+)"\s+(.+)/i);
    if (!match) { await context.sendActivity('**Usage:** `/publish "Story title" May 20`'); return; }

    const [, title, dateStr] = match;
    const parsed = new Date(`${dateStr} 2026`);
    if (isNaN(parsed)) { await context.sendActivity(`Could not parse date: **${dateStr}**`); return; }
    const publish_date = parsed.toISOString().split("T")[0];

    let beat = "General", beatHint = false;
    try { beat = await db.getBeatForUser(senderId); if (beat === "General") beatHint = true; } catch {}

    let conflict = null;
    try {
      const upcoming = await db.getUpcoming(365);
      conflict = upcoming.find(s => s.publish_date === publish_date && s.author !== sender) ?? null;
    } catch {}

    let saved;
    try { saved = await db.insertPublication({ title, author: sender, author_id: senderId, beat, publish_date }); }
    catch (err) { await context.sendActivity(dbError(err)); return; }

    const style = beatStyle(beat);
    const card = CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: "✅ Publication registered", weight: "Bolder", size: "Medium", color: "Good" },
        { type: "FactSet", facts: [
          { title: "Story",  value: title },
          { title: "Author", value: sender },
          { title: "Date",   value: new Date(publish_date + "T12:00:00Z").toDateString() },
          { title: "Beat",   value: style.label },
          { title: "ID",     value: saved.id },
        ]},
        ...(conflict ? [{ type: "TextBlock", text: `⚠️ **Conflict:** ${conflict.author} is also publishing on this date ("${conflict.title}")`, color: "Warning", wrap: true }] : []),
        ...(beatHint ? [{ type: "TextBlock", text: "💡 Tip: ask your editor to assign your beat with `/setbeat [your name] [beat]`", isSubtle: true, wrap: true }] : []),
      ],
      actions: [{ type: "Action.Submit", title: "🗑 Remove", data: { action: "remove", id: saved.id } }],
    });
    await context.sendActivity({ attachments: [card] });
  }

  async handleSchedule(context) {
    let upcoming;
    try { upcoming = await db.getUpcoming(14); }
    catch (err) { await context.sendActivity(dbError(err)); return; }

    if (upcoming.length === 0) { await context.sendActivity("No publications in the next 14 days. Use `/publish` to add one."); return; }

    const conflicts = findConflicts(upcoming);
    const byDate = {};
    for (const s of upcoming) { if (!byDate[s.publish_date]) byDate[s.publish_date] = []; byDate[s.publish_date].push(s); }

    const dateBlocks = Object.entries(byDate).flatMap(([dateStr, items]) => {
      const label = new Date(dateStr + "T12:00:00Z").toLocaleDateString("en-GB", { weekday: "short", month: "short", day: "numeric" });
      return [
        { type: "ColumnSet", separator: true, columns: [{ type: "Column", width: "stretch", items: [{ type: "TextBlock", text: `**${label}**${items.length > 1 ? "  ⚠️" : ""}`, size: "Small", weight: "Bolder", color: items.length > 1 ? "Warning" : "Accent" }] }] },
        ...items.map(s => ({ type: "ColumnSet", columns: [
          { type: "Column", width: "auto",    items: [{ type: "TextBlock", text: beatStyle(s.beat).label, size: "Small", isSubtle: true }] },
          { type: "Column", width: "stretch", items: [{ type: "TextBlock", text: `**${s.author}** — ${s.title}`, wrap: true, size: "Small" }] },
        ]})),
      ];
    });

    const conflictBlock = conflicts.length > 0 ? [{ type: "Container", style: "warning", items: [{ type: "TextBlock", text: `⚠️ **${conflicts.length} conflict(s) detected**\n` + conflicts.map(c => `• ${new Date(c.date + "T12:00:00Z").toDateString()}: ${c.authors.join(" and ")} both publishing`).join("\n"), wrap: true }] }] : [];

    const card = CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: "📅 Publication schedule — next 14 days", weight: "Bolder", size: "Medium" },
        { type: "TextBlock", text: `${upcoming.length} piece(s) across ${Object.keys(byDate).length} date(s)`, isSubtle: true, size: "Small" },
        ...dateBlocks, ...conflictBlock,
      ],
    });
    await context.sendActivity({ attachments: [card] });
  }

  async handleMy(context, sender) {
    let mine;
    try { mine = await db.getByAuthor(sender); }
    catch (err) { await context.sendActivity(dbError(err)); return; }

    if (mine.length === 0) { await context.sendActivity(`No upcoming pieces for you, ${sender}. Use \`/publish\` to add one.`); return; }

    const card = CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: "📝 Your upcoming pieces", weight: "Bolder", size: "Medium" },
        ...mine.map(s => ({ type: "ColumnSet", columns: [
          { type: "Column", width: "auto",    items: [{ type: "TextBlock", text: new Date(s.publish_date + "T12:00:00Z").toLocaleDateString("en-GB", { month: "short", day: "numeric" }), color: "Accent", weight: "Bolder" }] },
          { type: "Column", width: "stretch", items: [{ type: "TextBlock", text: s.title, wrap: true }] },
          { type: "Column", width: "auto",    items: [{ type: "TextBlock", text: beatStyle(s.beat).label, isSubtle: true, size: "Small" }] },
        ]})),
      ],
    });
    await context.sendActivity({ attachments: [card] });
  }

  async handleConflicts(context) {
    let upcoming;
    try { upcoming = await db.getUpcoming(14); }
    catch (err) { await context.sendActivity(dbError(err)); return; }

    const conflicts = findConflicts(upcoming);
    if (conflicts.length === 0) { await context.sendActivity("✅ No scheduling conflicts in the next 14 days."); return; }

    const card = CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: `⚠️ ${conflicts.length} conflict(s) found`, weight: "Bolder", size: "Medium", color: "Warning" },
        ...conflicts.map(c => ({ type: "TextBlock", text: `• **${new Date(c.date + "T12:00:00Z").toDateString()}** — ${c.authors.join(" and ")} both have pieces`, wrap: true })),
      ],
    });
    await context.sendActivity({ attachments: [card] });
  }

  async handleBeat(context, beat) {
    if (!beat) { await context.sendActivity("Usage: `/beat Politics`"); return; }
    let filtered;
    try { filtered = await db.getByBeat(beat); }
    catch (err) { await context.sendActivity(dbError(err)); return; }

    if (filtered.length === 0) { await context.sendActivity(`No upcoming pieces under beat: **${beat}**`); return; }

    const card = CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: `Beat: ${beatStyle(beat).label}`, weight: "Bolder", size: "Medium" },
        ...filtered.map(s => ({ type: "ColumnSet", columns: [
          { type: "Column", width: "auto",    items: [{ type: "TextBlock", text: new Date(s.publish_date + "T12:00:00Z").toLocaleDateString("en-GB", { month: "short", day: "numeric" }), color: "Accent", weight: "Bolder" }] },
          { type: "Column", width: "stretch", items: [{ type: "TextBlock", text: `**${s.author}** — ${s.title}`, wrap: true }] },
        ]})),
      ],
    });
    await context.sendActivity({ attachments: [card] });
  }

  async handleSetBeat(context, text, senderId) {
    const match = text.match(/\/setbeat\s+(.+?)\s+(Politics|Tech|Culture|Economy|Health|General)$/i);
    if (!match) {
      await context.sendActivity("**Usage:** `/setbeat [journalist name] [beat]`\nValid beats: Politics, Tech, Culture, Economy, Health, General");
      return;
    }
    const [, journalistName, beat] = match;
    try { await db.setBeatForUser({ teams_user_id: journalistName, name: journalistName, beat }); }
    catch (err) { await context.sendActivity(dbError(err)); return; }
    await context.sendActivity(`✅ Beat **${beat}** assigned to **${journalistName}**.`);
  }

  helpCard() {
    return CardFactory.adaptiveCard({
      type: "AdaptiveCard", version: "1.5",
      body: [
        { type: "TextBlock", text: "📰 Newsroom Schedule Bot", weight: "Bolder", size: "Large" },
        { type: "TextBlock", text: "Manage your newsroom publication schedule directly in Teams.", wrap: true, isSubtle: true },
        { type: "FactSet", facts: [
          { title: "/publish",   value: '`/publish "Story title" May 20` — register a publish date' },
          { title: "/schedule",  value: "View next 14 days for all journalists" },
          { title: "/my",        value: "See your own upcoming pieces" },
          { title: "/conflicts", value: "Find scheduling clashes" },
          { title: "/beat",      value: "`/beat Politics` — filter by editorial beat" },
          { title: "/setbeat",   value: "`/setbeat Jane Smith Politics` — assign beat (editors)" },
        ]},
      ],
    });
  }
}

function findConflicts(items) {
  const byDate = {};
  for (const s of items) { if (!byDate[s.publish_date]) byDate[s.publish_date] = []; byDate[s.publish_date].push(s); }
  return Object.entries(byDate)
    .filter(([, arr]) => arr.length > 1)
    .map(([date, arr]) => ({ date, authors: [...new Set(arr.map(s => s.author))] }));
}

module.exports = { NewsroomScheduleBot };
