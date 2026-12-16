// Default To Do list resolution.
//
// Task tools accept an optional listId. When it is omitted, the list whose
// displayName exactly matches DEFAULT_LIST_NAME is looked up for the
// authenticated user. If that list is missing (or ambiguous), resolution fails
// with a clear error. It never falls back to another list.

export type ResolvedList = {
	listId: string;
	/** Display name of the list when resolved from the default; undefined when the caller passed an explicit listId. */
	defaultListName?: string;
	usedDefault: boolean;
};

export class DefaultListError extends Error {}

/** Minimal shape of the Graph client this module needs (easy to fake in tests). */
export type GraphGetter = {
	api(path: string): { get(): Promise<any> };
};

export function getDefaultListName(env: { DEFAULT_LIST_NAME?: string } | undefined): string | undefined {
	const name = env?.DEFAULT_LIST_NAME?.trim();
	return name ? name : undefined;
}

export async function resolveListId(
	client: GraphGetter,
	explicitListId: string | undefined | null,
	defaultListName: string | undefined,
): Promise<ResolvedList> {
	const explicit = explicitListId?.trim();
	if (explicit) {
		return { listId: explicit, usedDefault: false };
	}

	if (!defaultListName) {
		throw new DefaultListError(
			"No listId was provided and no default list is configured on the server (DEFAULT_LIST_NAME is unset). Pass a listId (use listTodoLists to find one).",
		);
	}

	const matches: Array<{ id: string; displayName: string }> = [];
	let next: string | undefined = "/me/todo/lists";
	let pages = 0;
	while (next && pages < 50) {
		const page: any = await client.api(next).get();
		for (const list of page?.value ?? []) {
			if (list?.displayName === defaultListName) {
				matches.push({ id: list.id, displayName: list.displayName });
			}
		}
		next = page?.["@odata.nextLink"];
		pages++;
	}

	if (matches.length === 0) {
		throw new DefaultListError(
			`No listId was provided and the default list "${defaultListName}" was not found for this user. No other list was used. Create a To Do list named exactly "${defaultListName}", or pass an explicit listId (use listTodoLists to find one).`,
		);
	}
	if (matches.length > 1) {
		throw new DefaultListError(
			`No listId was provided and ${matches.length} lists are named "${defaultListName}", so the default is ambiguous. No list was used. Pass an explicit listId (candidates: ${matches.map((m) => m.id).join(", ")}).`,
		);
	}

	return { listId: matches[0].id, defaultListName, usedDefault: true };
}

/** Text fragment for tool descriptions. */
export function defaultListNote(defaultListName: string | undefined): string {
	return defaultListName
		? `listId is optional: if omitted, the user's default list "${defaultListName}" (matched by exact name) is used. An explicit listId always overrides the default. If the default list does not exist, the call fails with an error instead of using another list.`
		: "listId is required: no default list is configured on this server.";
}

/** Description for the listId parameter. */
export function listIdParamDescription(defaultListName: string | undefined): string {
	return defaultListName
		? `The ID of the todo list. Optional: omit to use the default list "${defaultListName}". An explicit value always overrides the default.`
		: "The ID of the todo list (required: no default list is configured).";
}

export function serverInstructions(defaultListName: string | undefined): string {
	const base =
		"Microsoft To Do via Microsoft Graph for the signed-in user. Use listTodoLists to see all lists and their IDs.";
	if (!defaultListName) {
		return `${base} No default list is configured, so task tools (listTasks, getTask, createTask, updateTask, deleteTask) require a listId.`;
	}
	return [
		base,
		`Default list: "${defaultListName}". The task tools listTasks, getTask, createTask, updateTask and deleteTask take an optional listId. When listId is omitted, the server looks up the user's list named exactly "${defaultListName}" and uses it; the response states which list was used.`,
		"An explicit listId always overrides the default. Pass one whenever the user names a different list.",
		`If no list named "${defaultListName}" exists (or more than one does), the call returns an error and nothing is changed; no other list is ever substituted.`,
		"List-management tools (updateTodoList, deleteTodoList) always require an explicit listId and never use the default.",
	].join(" ");
}

export function usedListNote(resolved: ResolvedList): string {
	return resolved.usedDefault
		? `Used default list "${resolved.defaultListName}" (listId: ${resolved.listId}).`
		: `Used list ${resolved.listId}.`;
}
