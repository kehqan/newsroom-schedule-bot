const { createClient } = require("@supabase/supabase-js");

const supabase = createClient(
  process.env.SUPABASE_URL,
  process.env.SUPABASE_ANON_KEY
);

// ─── Publications ────────────────────────────────────────────────────────────

async function insertPublication({ title, author, author_id, beat, publish_date }) {
  const { data, error } = await supabase
    .from("publications")
    .insert([{ title, author, author_id, beat, publish_date }])
    .select()
    .single();
  if (error) throw new Error(`insertPublication: ${error.message}`);
  return data;
}

async function getUpcoming(days = 14) {
  const today  = new Date().toISOString().split("T")[0];
  const future = new Date(Date.now() + days * 86400000).toISOString().split("T")[0];
  const { data, error } = await supabase
    .from("publications")
    .select("*")
    .gte("publish_date", today)
    .lte("publish_date", future)
    .order("publish_date", { ascending: true });
  if (error) throw new Error(`getUpcoming: ${error.message}`);
  return data;
}

async function getByAuthor(author) {
  const today = new Date().toISOString().split("T")[0];
  const { data, error } = await supabase
    .from("publications")
    .select("*")
    .eq("author", author)
    .gte("publish_date", today)
    .order("publish_date", { ascending: true });
  if (error) throw new Error(`getByAuthor: ${error.message}`);
  return data;
}

async function getByBeat(beat) {
  const today = new Date().toISOString().split("T")[0];
  const { data, error } = await supabase
    .from("publications")
    .select("*")
    .ilike("beat", beat)
    .gte("publish_date", today)
    .order("publish_date", { ascending: true });
  if (error) throw new Error(`getByBeat: ${error.message}`);
  return data;
}

async function deletePublication(id) {
  const { error } = await supabase.from("publications").delete().eq("id", id);
  if (error) throw new Error(`deletePublication: ${error.message}`);
}

// ─── Journalist Beats ────────────────────────────────────────────────────────

async function getBeatForUser(teamsUserId) {
  const { data, error } = await supabase
    .from("journalist_beats")
    .select("beat")
    .eq("teams_user_id", teamsUserId)
    .maybeSingle();
  if (error) throw new Error(`getBeatForUser: ${error.message}`);
  return data?.beat ?? "General";
}

async function setBeatForUser({ teams_user_id, name, beat }) {
  const { error } = await supabase
    .from("journalist_beats")
    .upsert([{ teams_user_id, name, beat, updated_at: new Date().toISOString() }], {
      onConflict: "teams_user_id",
    });
  if (error) throw new Error(`setBeatForUser: ${error.message}`);
}

module.exports = {
  insertPublication,
  getUpcoming,
  getByAuthor,
  getByBeat,
  deletePublication,
  getBeatForUser,
  setBeatForUser,
};
