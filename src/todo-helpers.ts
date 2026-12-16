// Small pure helpers for To Do tools. No imports so they run under `node --test`.

/** Encode an ID for use as a Microsoft Graph path segment (blocks path/query injection). */
export function seg(id: string): string {
	return encodeURIComponent(id);
}

/** Minimal Graph client shape used for pagination (easy to fake in tests). */
export type GraphGetter = {
	api(path: string): { get(): Promise<any> };
};

/** GET a Graph collection and follow @odata.nextLink. `truncated` is true if maxPages was hit. */
export async function collectPages(
	client: GraphGetter,
	path: string,
	maxPages = 100,
): Promise<{ items: any[]; truncated: boolean }> {
	const items: any[] = [];
	let next: string | undefined = path;
	let pages = 0;
	while (next && pages < maxPages) {
		const page: any = await client.api(next).get();
		items.push(...(page?.value ?? []));
		next = page?.["@odata.nextLink"];
		pages++;
	}
	return { items, truncated: !!next };
}

/** Like collectPages but throws instead of silently returning a partial result. */
export async function getAllPages(client: GraphGetter, path: string, maxPages = 100): Promise<any[]> {
	const { items, truncated } = await collectPages(client, path, maxPages);
	if (truncated) throw new Error(`Result exceeded ${maxPages} pages for ${path.split("?")[0]}; not returning a partial list.`);
	return items;
}

/**
 * Collect with a larger page size ($top=100) to save subrequests. If Graph rejects
 * $top for this collection, retry with the default page size.
 */
export async function collectPagesLarge(client: GraphGetter, path: string, maxPages = 100) {
	try {
		return await collectPages(client, `${path}${path.includes("?") ? "&" : "?"}$top=100`, maxPages);
	} catch {
		return await collectPages(client, path, maxPages);
	}
}

/** "2026-12-15 09:30 HST" in the given IANA time zone. */
export function formatTimestamp(date: Date, timeZone: string): string {
	const parts = new Intl.DateTimeFormat("en-US", {
		timeZone,
		year: "numeric",
		month: "2-digit",
		day: "2-digit",
		hour: "2-digit",
		minute: "2-digit",
		hour12: false,
		timeZoneName: "short",
	}).formatToParts(date);
	const get = (t: string) => parts.find((p) => p.type === t)?.value ?? "";
	const hour = get("hour") === "24" ? "00" : get("hour");
	return `${get("year")}-${get("month")}-${get("day")} ${hour}:${get("minute")} ${get("timeZoneName")}`.trim();
}

function escapeHtml(s: string): string {
	return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/**
 * Append a timestamped note to an existing task body without losing what is there.
 * Keeps the existing content type (text or html).
 */
export function appendToBody(
	existing: { content?: string; contentType?: string } | undefined | null,
	note: string,
	stamp: string,
): { content: string; contentType: "text" | "html" } {
	const prior = existing?.content ?? "";
	const isHtml = (existing?.contentType ?? "text").toLowerCase() === "html";
	if (isHtml) {
		const entry = `<p>[${escapeHtml(stamp)}] ${escapeHtml(note).replace(/\n/g, "<br>")}</p>`;
		if (/<\/body>/i.test(prior)) {
			return { content: prior.replace(/<\/body>/i, `${entry}</body>`), contentType: "html" };
		}
		return { content: prior + entry, contentType: "html" };
	}
	const entry = `[${stamp}] ${note}`;
	const trimmed = prior.replace(/\s+$/, "");
	return { content: trimmed ? `${trimmed}\n\n${entry}` : entry, contentType: "text" };
}

function plain(s: string | undefined): string {
	return (s ?? "").replace(/<[^>]*>/g, " ").replace(/&nbsp;/g, " ");
}

/** Case-insensitive match: every whitespace-separated term must appear in title, notes or categories. */
export function taskMatches(task: any, query: string): boolean {
	const terms = query.toLowerCase().split(/\s+/).filter(Boolean);
	if (terms.length === 0) return false;
	const hay = [task?.title, plain(task?.body?.content), ...(task?.categories ?? [])].join(" ").toLowerCase();
	return terms.every((t) => hay.includes(t));
}

function tokens(s: string): Set<string> {
	const stop = new Set(["the", "a", "an", "and", "or", "to", "of", "for", "in", "on", "with", "is", "it", "be", "add", "make"]);
	return new Set(
		s
			.toLowerCase()
			.split(/[^a-z0-9]+/)
			.filter((w) => w.length > 2 && !stop.has(w)),
	);
}

/** Jaccard similarity of meaningful words, 0..1. */
export function similarity(a: string, b: string): number {
	const A = tokens(a);
	const B = tokens(b);
	if (A.size === 0 || B.size === 0) return 0;
	let inter = 0;
	for (const w of A) if (B.has(w)) inter++;
	return inter / (A.size + B.size - inter);
}

export type Proposal = {
	title: string;
	observedFriction: string;
	evidence: string;
	estimatedFrequency: string;
	proposedImprovement: string;
	simplestAlternative: string;
	estimatedSavings: string;
	complexityAndMaintenance: string;
	successCriterion: string;
	isExempt?: boolean;
};

export function proposalBody(p: Proposal, stamp: string, protocolVersion: string): string {
	return [
		`Proposed: ${stamp} (protocol v${protocolVersion})`,
		`Status: awaiting Mars's approval${p.isExempt ? " (security fix or restoration of broken functionality: exempt from weekly limit)" : ""}`,
		"",
		`Observed friction:\n${p.observedFriction}`,
		`Evidence / examples:\n${p.evidence}`,
		`Estimated frequency:\n${p.estimatedFrequency}`,
		`Proposed improvement:\n${p.proposedImprovement}`,
		`Simplest alternative (including doing nothing):\n${p.simplestAlternative}`,
		`Estimated weekly time or cognitive effort saved:\n${p.estimatedSavings}`,
		`Complexity and maintenance cost:\n${p.complexityAndMaintenance}`,
		`Measurable success criterion:\n${p.successCriterion}`,
	].join("\n\n");
}

/** Text used to compare a proposal with existing ones. */
export function proposalKey(title: string, friction: string): string {
	return `${title} ${friction}`;
}

/** Pull the "Observed friction" section back out of a stored proposal body. */
export function extractFriction(body: string | undefined): string {
	const m = /Observed friction:\s*\n([\s\S]*?)(?:\n\n[A-Z][^\n]*:\s*\n|$)/.exec(plain(body));
	return m ? m[1].trim() : "";
}

/** Existing proposals similar to a new one, most similar first. */
export function findSimilarProposals(
	existing: Array<{ id: string; title: string; status?: string; body?: { content?: string } }>,
	title: string,
	friction: string,
	threshold = 0.4,
): Array<{ id: string; title: string; status?: string; score: number }> {
	const key = proposalKey(title, friction);
	return existing
		.map((t) => {
			const score = Math.max(
				similarity(title, t.title ?? ""),
				similarity(key, proposalKey(t.title ?? "", extractFriction(t.body?.content))),
			);
			return { id: t.id, title: t.title, status: t.status, score: Math.round(score * 100) / 100 };
		})
		.filter((r) => r.score >= threshold)
		.sort((a, b) => b.score - a.score);
}

/**
 * Build a Graph dateTimeTimeZone. "YYYY-MM-DD" and local ISO times use `timeZone`;
 * inputs with "Z" or an offset are converted to UTC so the instant is preserved.
 */
export function toGraphDate(input: string, timeZone: string): { dateTime: string; timeZone: string } {
	const s = input.trim();
	if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return { dateTime: `${s}T00:00:00`, timeZone };
	if (/(Z|[+-]\d{2}:?\d{2})$/i.test(s)) {
		const d = new Date(s);
		if (Number.isNaN(d.getTime())) throw new Error(`Invalid date: ${input}`);
		return { dateTime: d.toISOString().slice(0, 19), timeZone: "UTC" };
	}
	return { dateTime: s, timeZone };
}
