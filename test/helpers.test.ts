// Run with: npm test  (Node >= 23 runs TypeScript directly)
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import {
	DefaultListError,
	getDefaultListName,
	resolveListId,
	serverInstructions,
} from "../src/default-list.ts";
import {
	appendToBody,
	collectPagesLarge,
	findSimilarProposals,
	formatTimestamp,
	getAllPages,
	proposalBody,
	seg,
	taskMatches,
} from "../src/todo-helpers.ts";
import { checkAllowed } from "../src/allowlist.ts";

function fakeGraph(pages: Record<string, any>) {
	const calls: string[] = [];
	return {
		calls,
		api: (p: string) => ({
			get: async () => {
				calls.push(p);
				if (!(p in pages)) throw new Error(`unexpected path ${p}`);
				return pages[p];
			},
		}),
	};
}
const N = "Someday/Maybe";

// ---- default list ----
test("explicit listId overrides default without a Graph call", async () => {
	const g = fakeGraph({});
	assert.deepEqual(await resolveListId(g, "abc", N), { listId: "abc", usedDefault: false });
	assert.equal(g.calls.length, 0);
});
test("default list resolved by exact name, across pages", async () => {
	const next = "https://graph.microsoft.com/v1.0/me/todo/lists?$skiptoken=x";
	const g = fakeGraph({
		"/me/todo/lists": { value: [{ id: "1", displayName: "Tasks" }], "@odata.nextLink": next },
		[next]: { value: [{ id: "9", displayName: N }] },
	});
	const r = await resolveListId(g, undefined, N);
	assert.equal(r.listId, "9");
	assert.equal(r.usedDefault, true);
});
test("blank listId is treated as omitted", async () => {
	const g = fakeGraph({ "/me/todo/lists": { value: [{ id: "2", displayName: N }] } });
	assert.equal((await resolveListId(g, "  ", N)).listId, "2");
});
test("missing default list errors and never falls back", async () => {
	const g = fakeGraph({
		"/me/todo/lists": { value: [{ id: "1", displayName: "Tasks" }, { id: "3", displayName: "someday/maybe" }] },
	});
	await assert.rejects(resolveListId(g, undefined, N), (e: any) => e instanceof DefaultListError && /not found/.test(e.message));
});
test("duplicate default lists error", async () => {
	const g = fakeGraph({ "/me/todo/lists": { value: [{ id: "a", displayName: N }, { id: "b", displayName: N }] } });
	await assert.rejects(resolveListId(g, undefined, N), /ambiguous/);
});
test("unset DEFAULT_LIST_NAME errors", async () => {
	await assert.rejects(resolveListId(fakeGraph({}), undefined, getDefaultListName({})), /DEFAULT_LIST_NAME is unset/);
});
test("server instructions name the default list", () => {
	const s = serverInstructions(N);
	assert.ok(s.includes(`"${N}"`));
	assert.ok(!s.includes("undefined"));
});

// ---- helpers ----
test("seg encodes path and query characters", () => {
	assert.equal(seg("AAMk=="), "AAMk%3D%3D");
	assert.equal(seg("../me?$x"), "..%2Fme%3F%24x");
});
test("getAllPages follows nextLink", async () => {
	const g = fakeGraph({ "/a": { value: [1, 2], "@odata.nextLink": "/b" }, "/b": { value: [3] } });
	assert.deepEqual(await getAllPages(g, "/a"), [1, 2, 3]);
});
test("formatTimestamp uses Pacific/Honolulu", () => {
	assert.equal(formatTimestamp(new Date("2026-12-15T20:30:00Z"), "Pacific/Honolulu"), "2026-12-15 10:30 HST");
});
test("appendToBody keeps existing text notes", () => {
	const r = appendToBody({ content: "original thought\n", contentType: "text" }, "more", "2026-12-15 10:30 HST");
	assert.deepEqual(r, { content: "original thought\n\n[2026-12-15 10:30 HST] more", contentType: "text" });
});
test("appendToBody on empty notes", () => {
	assert.equal(appendToBody(undefined, "x", "T").content, "[T] x");
});
test("appendToBody keeps html notes and escapes input", () => {
	const r = appendToBody({ content: "<html><body><p>old</p></body></html>", contentType: "html" }, "a<b", "T");
	assert.equal(r.contentType, "html");
	assert.equal(r.content, "<html><body><p>old</p><p>[T] a&lt;b</p></body></html>");
});
test("taskMatches searches title, notes and categories", () => {
	const t = { title: "Call plumber", body: { content: "<p>about the <b>sink</b></p>" }, categories: ["Home"] };
	assert.ok(taskMatches(t, "plumber"));
	assert.ok(taskMatches(t, "SINK call"));
	assert.ok(taskMatches(t, "home"));
	assert.ok(!taskMatches(t, "plumber garage"));
	assert.ok(!taskMatches(t, "   "));
});

// ---- proposals ----
const proposal = {
	title: "Weekly review template",
	observedFriction: "Evening review takes too long because tasks are scattered",
	evidence: "Three reviews last week ran over 10 minutes",
	estimatedFrequency: "Daily",
	proposedImprovement: "Add a saved search",
	simplestAlternative: "Do nothing",
	estimatedSavings: "20 minutes/week",
	complexityAndMaintenance: "Low",
	successCriterion: "Reviews under 3 minutes for 2 weeks",
};
test("proposalBody includes all eight required fields", () => {
	const b = proposalBody(proposal, "2026-12-15 10:30 HST", "0.1.0");
	for (const label of [
		"Observed friction",
		"Evidence / examples",
		"Estimated frequency",
		"Proposed improvement",
		"Simplest alternative",
		"Estimated weekly time or cognitive effort saved",
		"Complexity and maintenance cost",
		"Measurable success criterion",
	]) {
		assert.ok(b.includes(label), label);
	}
});
test("findSimilarProposals flags near-duplicates, ignores unrelated", () => {
	const existing = [
		{ id: "1", title: "Proposal: Weekly review template", body: { content: proposalBody(proposal, "T", "0.1.0") } },
		{ id: "2", title: "Proposal: Encrypt backups", body: { content: "Observed friction:\nBackups are plain text\n\nEvidence / examples:\nx" } },
	];
	const hits = findSimilarProposals(existing, "Template for the evening review", "Evening review is slow, tasks scattered");
	assert.deepEqual(hits.map((h) => h.id), ["1"]);
});

// ---- allowlist (fail closed) ----
test("allowlist unset or blank blocks everyone", () => {
	assert.deepEqual(checkAllowed("abc", undefined), { allowed: false, configured: false });
	assert.deepEqual(checkAllowed("abc", " "), { allowed: false, configured: false });
});
test("allowlist matches the configured id only, case-insensitive", () => {
	assert.deepEqual(checkAllowed("ABC", "abc"), { allowed: true, configured: true });
	assert.deepEqual(checkAllowed("zzz", "abc"), { allowed: false, configured: true });
	assert.deepEqual(checkAllowed(undefined, "abc"), { allowed: false, configured: true });
	assert.deepEqual(checkAllowed("", "abc"), { allowed: false, configured: true });
});

// ---- protocol ----
test("protocol.json is valid and complete", () => {
	const p = JSON.parse(readFileSync(new URL("../src/protocol.json", import.meta.url), "utf8"));
	assert.match(p.version, /^\d+\.\d+\.\d+$/);
	assert.equal(p.principles.length, 10);
	assert.equal(p.evolution.requiredProposalFields.length, 8);
	assert.equal(p.evolution.proposalList, "Agent Playground");
	for (const l of ["Someday/Maybe", "Actions", "Projects", "Agent Playground"]) assert.ok(p.lists[l], l);
	assert.equal(p.changelog[0].version, p.version);
});

test("getAllPages throws rather than truncating silently", async () => {
	const g = fakeGraph({ "/a": { value: [1], "@odata.nextLink": "/a" } });
	await assert.rejects(getAllPages(g, "/a", 3), /exceeded 3 pages/);
});
test("collectPagesLarge adds $top and falls back if rejected", async () => {
	const ok = fakeGraph({ "/t?$top=100": { value: [1] } });
	assert.deepEqual(await collectPagesLarge(ok, "/t"), { items: [1], truncated: false });
	const noTop = fakeGraph({ "/t": { value: [2] } });
	assert.deepEqual(await collectPagesLarge(noTop, "/t"), { items: [2], truncated: false });
});
