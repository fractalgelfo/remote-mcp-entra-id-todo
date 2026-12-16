// Mars Brain task metadata convention (v1). No imports (unit-testable in Node).
//
// One source of truth per field:
//   Native Microsoft To Do fields:
//     deadline       -> dueDateTime
//     availableFrom  -> startDateTime
//     notification   -> reminderDateTime / isReminderOn
//     status, importance
//     contexts       -> categories prefixed with "@" (e.g. "@computer", "@errands")
//   Everything else lives in ONE human-readable block at the end of the task notes:
//
//     --- Mars Brain metadata v1 ---
//     itemType: action
//     projectId: AAMkAD...
//     --- end Mars Brain metadata ---
//
// Text outside the block is Mars's notes and is never rewritten by metadata updates.

export const META_VERSION = 1;
export const ITEM_TYPES = ["capture", "action", "question", "idea", "project", "decision", "insight"] as const;
export const ENERGY_LEVELS = ["low", "medium", "high"] as const;

export type Meta = {
	itemType?: (typeof ITEM_TYPES)[number];
	projectId?: string;
	area?: string;
	owner?: string;
	dependencies?: string[];
	estimatedMinutes?: number;
	energy?: (typeof ENERGY_LEVELS)[number];
	/** Self-reported originating agent (informational only, not a credential). */
	agent?: string;
};
export const META_KEYS: Array<keyof Meta> = [
	"itemType",
	"projectId",
	"area",
	"owner",
	"dependencies",
	"estimatedMinutes",
	"energy",
	"agent",
];

const START = `--- Mars Brain metadata v${META_VERSION} ---`;
const END = "--- end Mars Brain metadata ---";
// Markers must start a line, so values (single-line) can never end the block early.
const BLOCK_RE = /(?:^|\n+)--- Mars Brain metadata v(\d+) ---\n([\s\S]*?)\n--- end Mars Brain metadata ---[ \t]*(?=\n|$)\n?/;

/** Convert an HTML task body to plain text, keeping line breaks and link targets. */
export function htmlToText(html: string): string {
	return html
		.replace(/<(script|style)[\s\S]*?<\/\1>/gi, "")
		.replace(/<a\s[^>]*href="([^"]*)"[^>]*>([\s\S]*?)<\/a>/gi, (_m, href, text) =>
			text.replace(/<[^>]*>/g, "").trim() === href ? href : `${text} (${href})`,
		)
		.replace(/<br\s*\/?>/gi, "\n")
		.replace(/<\/(p|div|li|h[1-6]|tr)>/gi, "\n")
		.replace(/<[^>]*>/g, "")
		.replace(/&nbsp;/g, " ")
		.replace(/&lt;/g, "<")
		.replace(/&gt;/g, ">")
		.replace(/&quot;/g, '"')
		.replace(/&#39;|&#039;/g, "'")
		.replace(/&amp;/g, "&")
		.replace(/\r\n/g, "\n")
		.replace(/\n{3,}/g, "\n\n")
		.trim();
}

/** Plain text of a Graph itemBody. */
export function bodyText(body: { content?: string; contentType?: string } | undefined | null): string {
	const content = body?.content ?? "";
	return (body?.contentType ?? "text").toLowerCase() === "html" ? htmlToText(content) : content;
}

function clean(v: string): string {
	return v.replace(/[\r\n]+/g, " ").trim();
}

export function parseNotes(text: string): { notes: string; meta: Meta; version: number | null } {
	const m = BLOCK_RE.exec(text ?? "");
	if (!m) return { notes: text ?? "", meta: {}, version: null };
	const notes = (text.slice(0, m.index) + text.slice(m.index + m[0].length)).replace(/\s+$/, "");
	const meta: Meta = {};
	for (const line of m[2].split("\n")) {
		const i = line.indexOf(":");
		if (i < 0) continue;
		const key = line.slice(0, i).trim() as keyof Meta;
		const value = line.slice(i + 1).trim();
		if (!value || !META_KEYS.includes(key)) continue;
		if (key === "dependencies") meta.dependencies = value.split(",").map((s) => s.trim()).filter(Boolean);
		else if (key === "estimatedMinutes") {
			const n = Number(value);
			if (Number.isFinite(n)) meta.estimatedMinutes = n;
		} else if (key === "itemType") {
			if ((ITEM_TYPES as readonly string[]).includes(value)) meta.itemType = value as Meta["itemType"];
		} else if (key === "energy") {
			if ((ENERGY_LEVELS as readonly string[]).includes(value)) meta.energy = value as Meta["energy"];
		} else (meta as any)[key] = value;
	}
	return { notes, meta, version: Number(m[1]) };
}

export function isEmptyMeta(meta: Meta): boolean {
	return META_KEYS.every((k) => {
		const v = meta[k];
		return v === undefined || v === null || v === "" || (Array.isArray(v) && v.length === 0);
	});
}

export function renderNotes(notes: string, meta: Meta): string {
	const human = (notes ?? "").replace(/\s+$/, "");
	if (isEmptyMeta(meta)) return human;
	const lines: string[] = [];
	for (const k of META_KEYS) {
		const v = meta[k];
		if (v === undefined || v === null || v === "" || (Array.isArray(v) && v.length === 0)) continue;
		lines.push(`${k}: ${Array.isArray(v) ? v.map(clean).join(", ") : clean(String(v))}`);
	}
	const block = `${START}\n${lines.join("\n")}\n${END}`;
	return human ? `${human}\n\n${block}` : block;
}

/** Apply a patch. undefined = leave; null or listed in `clear` = remove. */
export function mergeMeta(meta: Meta, patch: Partial<Record<keyof Meta, any>>, clear: Array<keyof Meta> = []): Meta {
	const out: any = { ...meta };
	for (const k of META_KEYS) {
		if (k in patch && patch[k] !== undefined) {
			if (patch[k] === null) delete out[k];
			else out[k] = patch[k];
		}
	}
	for (const k of clear) delete out[k];
	return out;
}

/** Contexts are categories starting with "@". */
export function contextsFromCategories(categories: string[] | undefined): string[] {
	return (categories ?? []).filter((c) => c.startsWith("@")).map((c) => c.slice(1));
}

export function withContexts(categories: string[] | undefined, contexts: string[]): string[] {
	const others = (categories ?? []).filter((c) => !c.startsWith("@"));
	const ctx = contexts.map((c) => `@${c.replace(/^@/, "").trim()}`).filter((c) => c.length > 1);
	return Array.from(new Set([...others, ...ctx]));
}

/** Insert a timestamped entry into the human notes, keeping the metadata block last. */
export function appendEntry(text: string, entry: string): string {
	const { notes, meta } = parseNotes(text);
	const human = notes.replace(/\s+$/, "");
	return renderNotes(human ? `${human}\n\n${entry}` : entry, meta);
}

// ---------- move support ----------

const COPY_FIELDS = [
	"title",
	"importance",
	"status",
	"categories",
	"dueDateTime",
	"reminderDateTime",
	"isReminderOn",
	"startDateTime",
	"recurrence",
	"completedDateTime",
] as const;

/** Payload to recreate a task in another list with every field Graph lets us set. */
export function buildCopyPayload(task: any): Record<string, any> {
	const out: Record<string, any> = {};
	for (const f of COPY_FIELDS) {
		const v = task?.[f];
		if (v === undefined || v === null) continue;
		if (f === "completedDateTime" && task.status !== "completed") continue;
		out[f] = v;
	}
	if (task?.body?.content) out.body = { content: task.body.content, contentType: task.body.contentType ?? "text" };
	return out;
}

function sameDate(a: any, b: any): boolean {
	if (!a && !b) return true;
	if (!a || !b) return false;
	const norm = (d: any) => `${String(d.dateTime ?? "").slice(0, 19)}|${d.timeZone ?? ""}`;
	return norm(a) === norm(b);
}

/** Field-by-field comparison of source and copied task. Returns human-readable mismatches. */
export function verifyCopy(
	src: any,
	dst: any,
	srcChecklist: string[] = [],
	dstChecklist: string[] = [],
	srcLinks = 0,
	dstLinks = 0,
): string[] {
	const problems: string[] = [];
	if ((src.title ?? "") !== (dst.title ?? "")) problems.push("title");
	if (bodyText(src.body).trim() !== bodyText(dst.body).trim()) problems.push("notes");
	if ((src.status ?? "notStarted") !== (dst.status ?? "notStarted")) problems.push("status");
	if ((src.importance ?? "normal") !== (dst.importance ?? "normal")) problems.push("importance");
	const cats = (t: any) => [...(t.categories ?? [])].sort().join("|");
	if (cats(src) !== cats(dst)) problems.push("categories");
	if (!sameDate(src.dueDateTime, dst.dueDateTime)) problems.push("dueDateTime");
	if (!sameDate(src.startDateTime, dst.startDateTime)) problems.push("startDateTime");
	if (!sameDate(src.reminderDateTime, dst.reminderDateTime)) problems.push("reminderDateTime");
	if (!!src.isReminderOn !== !!dst.isReminderOn) problems.push("isReminderOn");
	if (!!src.recurrence !== !!dst.recurrence) problems.push("recurrence");
	if ([...srcChecklist].sort().join("\n") !== [...dstChecklist].sort().join("\n")) problems.push("checklistItems");
	if (srcLinks !== dstLinks) problems.push("linkedResources");
	return problems;
}

/** Tasks whose metadata references oldId (projectId or dependencies), with their rewritten notes. */
export function referenceUpdates(
	entries: Array<{ listId: string; task: any }>,
	oldId: string,
	newId: string,
): Array<{ listId: string; taskId: string; title: string; notes: string }> {
	const out: Array<{ listId: string; taskId: string; title: string; notes: string }> = [];
	for (const { listId, task } of entries) {
		const { notes, meta, version } = parseNotes(bodyText(task.body));
		if (version === null) continue;
		let changed = false;
		if (meta.projectId === oldId) {
			meta.projectId = newId;
			changed = true;
		}
		if (meta.dependencies?.includes(oldId)) {
			meta.dependencies = meta.dependencies.map((d) => (d === oldId ? newId : d));
			changed = true;
		}
		if (changed) out.push({ listId, taskId: task.id, title: task.title, notes: renderNotes(notes, meta) });
	}
	return out;
}

// ---------- filtering for dynamic views ----------

/** YYYY-MM-DD of a Graph dateTimeTimeZone in the given IANA zone. */
export function localDate(d: { dateTime?: string; timeZone?: string } | undefined | null, timeZone: string): string | null {
	if (!d?.dateTime) return null;
	if ((d.timeZone ?? "UTC") !== "UTC") return d.dateTime.slice(0, 10);
	const date = new Date(`${d.dateTime.replace(/Z$/, "")}Z`);
	if (Number.isNaN(date.getTime())) return d.dateTime.slice(0, 10);
	return new Intl.DateTimeFormat("en-CA", { timeZone, year: "numeric", month: "2-digit", day: "2-digit" }).format(date);
}

export function todayIn(timeZone: string, now = new Date()): string {
	return new Intl.DateTimeFormat("en-CA", { timeZone, year: "numeric", month: "2-digit", day: "2-digit" }).format(now);
}

export type TaskFilters = {
	itemType?: string;
	context?: string;
	energy?: string;
	owner?: string;
	area?: string;
	projectId?: string;
	maxMinutes?: number;
	availableNow?: boolean;
	dueOnOrBefore?: string;
};

export function matchesFilters(task: any, f: TaskFilters, timeZone: string, now = new Date()): boolean {
	const meta = parseNotes(bodyText(task?.body)).meta;
	const eq = (a?: string, b?: string) => (a ?? "").trim().toLowerCase() === (b ?? "").trim().toLowerCase();
	if (f.itemType && meta.itemType !== f.itemType) return false;
	if (f.energy && meta.energy !== f.energy) return false;
	if (f.owner && !eq(meta.owner, f.owner)) return false;
	if (f.area && !eq(meta.area, f.area)) return false;
	if (f.projectId && meta.projectId !== f.projectId) return false;
	if (f.context && !contextsFromCategories(task?.categories).some((c) => eq(c, f.context!.replace(/^@/, "")))) return false;
	if (f.maxMinutes !== undefined && !(meta.estimatedMinutes !== undefined && meta.estimatedMinutes <= f.maxMinutes)) return false;
	if (f.availableNow) {
		const start = localDate(task?.startDateTime, timeZone);
		if (start && start > todayIn(timeZone, now)) return false;
	}
	if (f.dueOnOrBefore) {
		const due = localDate(task?.dueDateTime, timeZone);
		if (!due || due > f.dueOnOrBefore) return false;
	}
	return true;
}
