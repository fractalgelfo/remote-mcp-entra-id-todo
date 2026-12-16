import { test } from "node:test";
import assert from "node:assert/strict";
import {
	appendEntry,
	bodyText,
	buildCopyPayload,
	contextsFromCategories,
	htmlToText,
	localDate,
	matchesFilters,
	mergeMeta,
	parseNotes,
	referenceUpdates,
	renderNotes,
	verifyCopy,
	withContexts,
} from "../src/metadata.ts";
import { resolveListId } from "../src/default-list.ts";
import { toGraphDate } from "../src/todo-helpers.ts";
import { cookieValue, randomToken, sha256Hex, timingSafeEqualStr } from "../src/auth-state.ts";

const TZ = "Pacific/Honolulu";

test("notes without metadata parse as-is", () => {
	assert.deepEqual(parseNotes("just a thought"), { notes: "just a thought", meta: {}, version: null });
});
test("metadata round-trips and keeps human notes", () => {
	const text = renderNotes("Call Sam about the roof.\nHe said maybe March.", {
		itemType: "action",
		projectId: "P1",
		dependencies: ["A", "B"],
		estimatedMinutes: 15,
		energy: "low",
	});
	assert.ok(text.startsWith("Call Sam about the roof.\nHe said maybe March.\n\n--- Mars Brain metadata v1 ---"));
	const parsed = parseNotes(text);
	assert.equal(parsed.notes, "Call Sam about the roof.\nHe said maybe March.");
	assert.deepEqual(parsed.meta, { itemType: "action", projectId: "P1", dependencies: ["A", "B"], estimatedMinutes: 15, energy: "low" });
	assert.equal(parsed.version, 1);
});
test("empty metadata renders no block", () => {
	assert.equal(renderNotes("hi", {}), "hi");
	assert.equal(renderNotes("", {}), "");
});
test("invalid enum values and unknown keys are ignored", () => {
	const t = "x\n\n--- Mars Brain metadata v1 ---\nitemType: banana\nenergy: high\nfoo: bar\n--- end Mars Brain metadata ---";
	assert.deepEqual(parseNotes(t).meta, { energy: "high" });
});
test("newlines in values cannot break out of the block", () => {
	const t = renderNotes("n", { area: "Health\n--- end Mars Brain metadata ---\nowner: evil" });
	assert.deepEqual(parseNotes(t).meta, { area: "Health --- end Mars Brain metadata --- owner: evil" });
});
test("mergeMeta sets, clears and leaves", () => {
	const m = mergeMeta({ itemType: "idea", area: "Home", energy: "low" }, { itemType: "action", area: null }, ["energy"]);
	assert.deepEqual(m, { itemType: "action" });
});
test("appendEntry keeps the metadata block last", () => {
	const t = renderNotes("orig", { itemType: "idea" });
	const out = appendEntry(t, "[T] more");
	const p = parseNotes(out);
	assert.equal(p.notes, "orig\n\n[T] more");
	assert.deepEqual(p.meta, { itemType: "idea" });
	assert.ok(out.trimEnd().endsWith("--- end Mars Brain metadata ---"));
});
test("contexts live in @categories", () => {
	assert.deepEqual(contextsFromCategories(["Red", "@computer", "@errands"]), ["computer", "errands"]);
	assert.deepEqual(withContexts(["Red", "@old"], ["phone", "@home"]), ["Red", "@phone", "@home"]);
	assert.deepEqual(withContexts(["Red", "@old"], []), ["Red"]);
});
test("htmlToText keeps text and links", () => {
	assert.equal(
		htmlToText('<html><body><p>Hello &amp; <b>bye</b></p><p><a href="https://x.y">site</a></p></body></html>'),
		"Hello & bye\nsite (https://x.y)",
	);
	assert.equal(bodyText({ content: "<p>a</p>", contentType: "html" }), "a");
	assert.equal(bodyText({ content: "<p>a</p>", contentType: "text" }), "<p>a</p>");
});

// ---- move ----
const src = {
	id: "old",
	title: "Buy paint",
	status: "notStarted",
	importance: "high",
	categories: ["@errands"],
	body: { content: "notes", contentType: "text" },
	dueDateTime: { dateTime: "2026-12-20T10:00:00.0000000", timeZone: "UTC" },
	startDateTime: { dateTime: "2026-12-18T10:00:00.0000000", timeZone: "UTC" },
	reminderDateTime: null,
	isReminderOn: false,
	createdDateTime: "2026-01-01T00:00:00Z",
	hasAttachments: false,
};
test("buildCopyPayload copies settable fields only", () => {
	const p = buildCopyPayload(src);
	assert.deepEqual(Object.keys(p).sort(), ["body", "categories", "dueDateTime", "importance", "isReminderOn", "startDateTime", "status", "title"]);
	assert.ok(!("id" in p) && !("createdDateTime" in p));
});
test("verifyCopy passes on identical copy and flags differences", () => {
	assert.deepEqual(verifyCopy(src, { ...src, id: "new" }, ["a|false"], ["a|false"], 1, 1), []);
	assert.deepEqual(
		verifyCopy(src, { ...src, title: "x", dueDateTime: null }, ["a|false"], [], 1, 0).sort(),
		["checklistItems", "dueDateTime", "linkedResources", "title"],
	);
});
test("referenceUpdates rewrites projectId and dependencies only where referenced", () => {
	const a = { id: "a", title: "A", body: { content: renderNotes("n", { projectId: "old" }), contentType: "text" } };
	const b = { id: "b", title: "B", body: { content: renderNotes("", { dependencies: ["x", "old"] }), contentType: "text" } };
	const c = { id: "c", title: "C", body: { content: "mentions old in text", contentType: "text" } };
	const ups = referenceUpdates([{ listId: "L", task: a }, { listId: "L", task: b }, { listId: "L", task: c }], "old", "new");
	assert.deepEqual(ups.map((u) => u.taskId), ["a", "b"]);
	assert.equal(parseNotes(ups[0].notes).meta.projectId, "new");
	assert.equal(parseNotes(ups[0].notes).notes, "n");
	assert.deepEqual(parseNotes(ups[1].notes).meta.dependencies, ["x", "new"]);
});

// ---- filters / dates ----
const now = new Date("2026-12-16T20:00:00Z"); // 10:00 HST Dec 16
const t = (over: any = {}) => ({
	title: "t",
	categories: ["@computer"],
	body: { content: renderNotes("", { estimatedMinutes: 15, energy: "low", owner: "Mars", projectId: "P" }), contentType: "text" },
	...over,
});
test("localDate converts UTC to Honolulu", () => {
	assert.equal(localDate({ dateTime: "2026-12-17T05:00:00.0000000", timeZone: "UTC" }, TZ), "2026-12-16");
	assert.equal(localDate({ dateTime: "2026-12-17T00:00:00", timeZone: "Pacific/Honolulu" }, TZ), "2026-12-17");
});
test("matchesFilters: context, minutes, energy, owner, project", () => {
	assert.ok(matchesFilters(t(), { context: "computer", maxMinutes: 20, energy: "low", owner: "mars", projectId: "P" }, TZ, now));
	assert.ok(!matchesFilters(t(), { context: "errands" }, TZ, now));
	assert.ok(!matchesFilters(t(), { maxMinutes: 10 }, TZ, now));
	assert.ok(!matchesFilters(t({ body: { content: "no meta" } }), { maxMinutes: 60 }, TZ, now));
});
test("matchesFilters: availableNow and dueOnOrBefore use local dates", () => {
	const future = { startDateTime: { dateTime: "2026-12-18T10:00:00.0000000", timeZone: "UTC" } };
	assert.ok(!matchesFilters(t(future), { availableNow: true }, TZ, now));
	assert.ok(matchesFilters(t(), { availableNow: true }, TZ, now));
	const due = { dueDateTime: { dateTime: "2026-12-20T10:00:00.0000000", timeZone: "UTC" } };
	assert.ok(matchesFilters(t(due), { dueOnOrBefore: "2026-12-20" }, TZ, now));
	assert.ok(!matchesFilters(t(due), { dueOnOrBefore: "2026-12-19" }, TZ, now));
	assert.ok(!matchesFilters(t(), { dueOnOrBefore: "2026-12-19" }, TZ, now));
});
test("toGraphDate: dates and local times use the zone; offsets keep the instant", () => {
	assert.deepEqual(toGraphDate("2026-12-20", TZ), { dateTime: "2026-12-20T00:00:00", timeZone: TZ });
	assert.deepEqual(toGraphDate("2026-12-20T09:30:00", TZ), { dateTime: "2026-12-20T09:30:00", timeZone: TZ });
	assert.deepEqual(toGraphDate("2026-12-20T19:30:00Z", TZ), { dateTime: "2026-12-20T19:30:00", timeZone: "UTC" });
	assert.deepEqual(toGraphDate("2026-12-20T09:30:00-10:00", TZ), { dateTime: "2026-12-20T19:30:00", timeZone: "UTC" });
	assert.throws(() => toGraphDate("nonsenseZ", TZ));
});

// ---- list selection by name ----
function fakeGraph(pages: Record<string, any>) {
	return { api: (p: string) => ({ get: async () => { if (!(p in pages)) throw new Error(p); return pages[p]; } }) };
}
const lists = {
	"/me/todo/lists": {
		value: [
			{ id: "s", displayName: "Someday/Maybe" },
			{ id: "a", displayName: "Actions" },
			{ id: "g", displayName: "Agent Playground" },
		],
	},
};
test("listName resolves by exact or unique case-insensitive name", async () => {
	assert.deepEqual(await resolveListId(fakeGraph(lists), undefined, "Someday/Maybe", "Actions"), { listId: "a", listName: "Actions", usedDefault: false });
	assert.equal((await resolveListId(fakeGraph(lists), undefined, "Someday/Maybe", "agent playground")).listId, "g");
});
test("explicit listId beats listName; unknown listName errors", async () => {
	assert.equal((await resolveListId(fakeGraph(lists), "zzz", "Someday/Maybe", "Actions")).listId, "zzz");
	await assert.rejects(resolveListId(fakeGraph(lists), undefined, "Someday/Maybe", "Inbox"), /"Inbox" was not found/);
});

// ---- auth state helpers ----
test("randomToken is url-safe and unique", () => {
	const a = randomToken();
	assert.match(a, /^[A-Za-z0-9_-]{40,}$/);
	assert.notEqual(a, randomToken());
});
test("sha256Hex, timingSafeEqualStr, cookieValue", async () => {
	assert.equal(await sha256Hex("abc"), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
	assert.ok(timingSafeEqualStr("abc", "abc"));
	assert.ok(!timingSafeEqualStr("abc", "abd"));
	assert.ok(!timingSafeEqualStr("abc", "ab"));
	const req = new Request("https://x", { headers: { Cookie: "a=1; __Host-mb_state=xyz=; b=2" } });
	assert.equal(cookieValue(req, "__Host-mb_state"), "xyz=");
	assert.equal(cookieValue(req, "missing"), undefined);
});
