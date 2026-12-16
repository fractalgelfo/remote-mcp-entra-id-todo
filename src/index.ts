import OAuthProvider from "@cloudflare/workers-oauth-provider";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { McpAgent } from "agents/mcp";
import { Client } from "@microsoft/microsoft-graph-client";
import { z } from "zod";
import { ENTRA_SCOPE, EntraHandler } from "./entra-handler";
import {
	defaultListNote,
	findListsByName,
	getDefaultListName,
	listIdParamDescription,
	listNameParamDescription,
	resolveListId,
	serverInstructions,
	usedListNote,
} from "./default-list";
import {
	ENERGY_LEVELS,
	ITEM_TYPES,
	META_KEYS,
	type Meta,
	appendEntry,
	bodyText,
	buildCopyPayload,
	contextsFromCategories,
	matchesFilters,
	mergeMeta,
	parseNotes,
	referenceUpdates,
	renderNotes,
	verifyCopy,
	withContexts,
} from "./metadata";
import { refreshUpstreamToken, type Props } from "./utils";
import protocol from "./protocol.json";
import { checkAllowed } from "./allowlist";
import {
	appendToBody,
	collectPagesLarge,
	findSimilarProposals,
	formatTimestamp,
	getAllPages,
	proposalBody,
	seg,
	taskMatches,
	toGraphDate,
} from "./todo-helpers";

const FALLBACK_TIMEZONE = "Pacific/Honolulu";
const PLAYGROUND_LIST_NAME = "Agent Playground";
/** Lists that deleteTodoList refuses to delete. */
const PROTECTED_LISTS = ["someday/maybe", "actions", "projects", "agent playground", "tasks", "groceries"];

const NOT_AUTHORIZED = {
	content: [{ type: "text" as const, text: "Not authorized: this Microsoft account is not the configured owner (ALLOWED_USER_ID)." }],
	isError: true,
};

export class EntraIDTodoMCP extends McpAgent<Env, Record<string, never>, Props> {
	// @ts-expect-error - Type mismatch due to duplicate @modelcontextprotocol/sdk versions in dependency tree
	server = new McpServer(
		{
			name: "Microsoft Entra OAuth Todo MCP Server",
			version: "1.0.0",
		},
		{
			instructions: `${serverInstructions(getDefaultListName(this.env))} Call getProtocol once per session (protocol v${protocol.version}) before capturing, editing or reviewing tasks; it defines how to treat captures, notes, dates, reviews and improvement proposals.`,
		},
	);

	async init() {
		const defaultListName = getDefaultListName(this.env);
		const optionalListId = z.string().optional().describe(listIdParamDescription(defaultListName));

		const optionalListName = z.string().optional().describe(listNameParamDescription(defaultListName));

		// Owner allowlist (fail closed). Also covers grants issued before it was configured.
		// The HTTP layer checks every request too; this is defense in depth.
		if (!checkAllowed(this.props?.id, this.env.ALLOWED_USER_ID).allowed) {
			console.warn(`MCP session refused: Graph user id not allowed: ${this.props?.id}`);
			return;
		}
		// Re-check on every tool call (props are refreshed per request).
		const registerTool = (this.server as any).tool.bind(this.server);
		(this.server as any).tool = (...args: any[]) => {
			const handler = args[args.length - 1];
			args[args.length - 1] = async (...a: any[]) =>
				checkAllowed(this.props?.id, this.env.ALLOWED_USER_ID).allowed ? handler(...a) : NOT_AUTHORIZED;
			return registerTool(...args);
		};

		// Optional Mars Brain metadata (see src/metadata.ts and getProtocol).
		const metaShape = {
			itemType: z.enum(ITEM_TYPES).optional().describe("Optional: capture, action, question, idea, project, decision or insight. Never mark something an action or project unless Mars committed to it."),
			projectId: z.string().optional().describe("Optional: task ID of the related project (in the Projects list)"),
			area: z.string().optional().describe("Optional: ongoing area of responsibility"),
			owner: z.string().optional().describe("Optional: who does it (Mars, agent, or a person's name)"),
			dependencies: z.array(z.string()).optional().describe("Optional: task IDs that must be completed first"),
			estimatedMinutes: z.number().int().min(1).max(100000).optional().describe("Optional: estimated minutes"),
			energy: z.enum(ENERGY_LEVELS).optional().describe("Optional: energy required (low, medium, high)"),
			agent: z.string().max(100).optional().describe("Optional: name of the agent creating/editing this (informational, not a credential)"),
		};
		const pickMeta = (args: Record<string, any>): Meta => {
			const m: any = {};
			for (const k of META_KEYS) if (args[k] !== undefined) m[k] = args[k];
			return m;
		};
		const availableFromParam = z
			.string()
			.optional()
			.describe("Optional: earliest date the item can be acted on (YYYY-MM-DD or ISO). Stored in the native startDateTime. Not a deadline and not a reminder.");
		const contextsParam = z
			.array(z.string())
			.optional()
			.describe('Optional: contexts like "computer", "phone", "errands", "home". Stored as categories prefixed with "@".');
		/** Mars Brain view of a task: native dates + parsed metadata. */
		const marsBrainView = (task: any) => ({
			metadata: parseNotes(bodyText(task.body)).meta,
			contexts: contextsFromCategories(task.categories),
			availableFrom: task.startDateTime ?? null,
			deadline: task.dueDateTime ?? null,
			reminder: task.isReminderOn ? (task.reminderDateTime ?? null) : null,
		});
		// Simple test tool
		this.server.tool(
			"add",
			"Add two numbers",
			{ a: z.number(), b: z.number() },
			async ({ a, b }) => ({
				content: [{ text: String(a + b), type: "text" }],
			}),
		);

		// Get current user profile
		this.server.tool(
			"getUserProfile",
			"Get the authenticated user's profile from Microsoft Graph",
			{},
			async () => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const user = await client.api("/me").get();
					return {
						content: [
							{
								text: JSON.stringify(user, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error fetching user profile: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// List all todo task lists
		this.server.tool(
			"listTodoLists",
			"Get all todo task lists for the authenticated user",
			{},
			async () => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const lists = { value: await getAllPages(client, "/me/todo/lists") };
					return {
						content: [
							{
								text: JSON.stringify(lists, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error fetching todo lists: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Create a new todo task list
		this.server.tool(
			"createTodoList",
			"Create a new todo task list",
			{
				displayName: z.string().describe("The name of the task list"),
			},
			async ({ displayName }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const newList = await client.api("/me/todo/lists").post({
						displayName,
					});
					return {
						content: [
							{
								text: JSON.stringify(newList, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error creating todo list: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Get tasks from a specific todo list
		this.server.tool(
			"listTasks",
			`Get all tasks from a todo list. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
			},
			async ({ listId: listIdArg, listName }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const listId = resolved.listId;
					const { items: allTasks, truncated } = await collectPagesLarge(client, `/me/todo/lists/${seg(listId)}/tasks`);
					const tasks = { value: allTasks };
					
					// Get the user's timezone
					const userTimeZone = this.env.DEFAULT_TIMEZONE || FALLBACK_TIMEZONE;
					
					// Transform the tasks to include timezone-aware dates
					const transformedTasks = {
						...tasks,
						value: tasks.value.map((task: any) => {
							const transformedTask = { ...task, marsBrain: marsBrainView(task) };
							
							// Convert due date to user's timezone if it exists
							if (task.dueDateTime?.dateTime && (task.dueDateTime.timeZone ?? "UTC") === "UTC") {
								const utcDate = new Date(task.dueDateTime.dateTime + 'Z');
								transformedTask.dueDateTime = {
									dateLocal: utcDate.toLocaleDateString('en-GB', {
										timeZone: userTimeZone,
										year: 'numeric',
										month: '2-digit',
										day: '2-digit'
									})
								};
							}
							
							// Convert reminder date to user's timezone if it exists
							if (task.reminderDateTime?.dateTime && (task.reminderDateTime.timeZone ?? "UTC") === "UTC") {
								const utcDate = new Date(task.reminderDateTime.dateTime + 'Z');
								transformedTask.reminderDateTime = {
									dateTimeLocal: utcDate.toLocaleString('en-GB', { 
										timeZone: userTimeZone,
										year: 'numeric',
										month: '2-digit',
										day: '2-digit',
										hour: '2-digit',
										minute: '2-digit',
										second: '2-digit',
										hour12: false
									})
								};
							}
							
							return transformedTask;
						})
					};
					
					return {
						content: [
							{ text: `${usedListNote(resolved)} ${allTasks.length} task(s).${truncated ? " WARNING: list too large, not all tasks returned; use searchTasks filters." : ""}`, type: "text" },
							{
								text: JSON.stringify(transformedTasks, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error fetching tasks: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Create a new task in a todo list
		this.server.tool(
			"createTask",
			`Create a new task in a todo list. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				title: z.string().describe("The title of the task"),
				body: z.string().optional().describe("The task body/description"),
				dueDateTime: z.string().optional().describe("Actual deadline only (YYYY-MM-DD or ISO local time). Never invent one."),
				reminderDateTime: z.string().optional().describe("When to notify, local time in ISO format (e.g., 2025-01-15T09:00:00). Turns the reminder on unless isReminderOn is false. Not a deadline."),
				isReminderOn: z.boolean().optional().describe("Whether reminder is enabled for this task"),
				importance: z.enum(["low", "normal", "high"]).optional().default("normal").describe("Task importance level"),
				categories: z.array(z.string()).optional().describe("Categories/tags for the task"),
				timeZone: z.string().optional().nullable().describe("Time zone for dates. If not specified, set to null to use server default. Examples: 'Pacific/Honolulu', 'America/New_York', 'Asia/Tokyo'"),
				availableFrom: availableFromParam,
				contexts: contextsParam,
				...metaShape,
			},
			async ({ listId: listIdArg, listName, title, body, dueDateTime, reminderDateTime, isReminderOn, importance, categories, timeZone, availableFrom, contexts, ...metaArgs }) => {
				const effectiveTimeZone = timeZone || this.env.DEFAULT_TIMEZONE || FALLBACK_TIMEZONE;
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const listId = resolved.listId;
					const taskData: any = {
						title,
						importance,
					};

					const notes = renderNotes(body ?? "", pickMeta(metaArgs));
					if (notes) {
						taskData.body = {
							content: notes,
							contentType: "text",
						};
					}

					if (dueDateTime) {
						taskData.dueDateTime = toGraphDate(dueDateTime, effectiveTimeZone);
					}

					if (reminderDateTime) {
						taskData.reminderDateTime = toGraphDate(reminderDateTime, effectiveTimeZone);
					}

					if (availableFrom) {
						taskData.startDateTime = toGraphDate(availableFrom, effectiveTimeZone);
					}

					if (isReminderOn !== undefined) {
						taskData.isReminderOn = isReminderOn;
					} else if (reminderDateTime) {
						// A reminder time without isReminderOn would never fire.
						taskData.isReminderOn = true;
					}

					const allCategories = contexts?.length ? withContexts(categories, contexts) : categories;
					if (allCategories && allCategories.length > 0) {
						taskData.categories = allCategories;
					}

					const newTask = await client.api(`/me/todo/lists/${seg(listId)}/tasks`).post(taskData);
					return {
						content: [
							{ text: usedListNote(resolved), type: "text" },
							{
								text: JSON.stringify(newTask, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error creating task: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Update an existing task
		this.server.tool(
			"updateTask",
			`Update an existing task in a todo list. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				taskId: z.string().describe("The ID of the task to update"),
				title: z.string().optional().describe("New title for the task"),
				body: z.string().optional().describe("REPLACES the human-written task notes (the Mars Brain metadata block is kept). To add context while keeping existing notes, use appendNote instead."),
				status: z.enum(["notStarted", "inProgress", "completed", "waitingOnOthers", "deferred"]).optional().describe("Task status"),
				importance: z.enum(["low", "normal", "high"]).optional().describe("Task importance level"),
				dueDateTime: z.string().optional().describe("New due date in ISO format (e.g., 2025-01-15T00:00:00 or 2025-01-15T16:00:00)"),
				reminderDateTime: z.string().optional().describe("New reminder date in ISO format (e.g., 2025-01-15T09:00:00 or 2025-01-15T16:00:00)"),
				isReminderOn: z.boolean().optional().describe("Whether reminder is enabled for this task"),
				categories: z.array(z.string()).optional().describe("Categories/tags for the task"),
				timeZone: z.string().optional().nullable().describe("Time zone for dates. If not specified, set to null to use server default. Examples: 'Pacific/Honolulu', 'America/New_York', 'Asia/Tokyo'"),
				clearDueDate: z.boolean().optional().describe("Set true to remove the existing due date. Ignored if dueDateTime is also given."),
				clearReminder: z.boolean().optional().describe("Set true to remove the existing reminder (also turns the reminder off). Ignored if reminderDateTime is also given."),
				availableFrom: availableFromParam,
				clearAvailableFrom: z.boolean().optional().describe("Set true to remove the availableFrom (startDateTime) date. Ignored if availableFrom is also given."),
			},
			async ({ listId: listIdArg, listName, taskId, title, body, status, importance, dueDateTime, reminderDateTime, isReminderOn, categories, timeZone, clearDueDate, clearReminder, availableFrom, clearAvailableFrom }) => {
				const effectiveTimeZone = timeZone || this.env.DEFAULT_TIMEZONE || FALLBACK_TIMEZONE;
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const listId = resolved.listId;
					const updates: any = {};

					if (title) updates.title = title;
					if (status) updates.status = status;
					if (importance) updates.importance = importance;
					
					if (body) {
						// Keep the existing metadata block; replace only the human notes.
						const current = await client.api(`/me/todo/lists/${seg(listId)}/tasks/${seg(taskId)}`).get();
						const { meta } = parseNotes(bodyText(current.body));
						updates.body = {
							content: renderNotes(body, meta),
							contentType: "text",
						};
					}

					if (dueDateTime) {
						updates.dueDateTime = toGraphDate(dueDateTime, effectiveTimeZone);
					}

					if (reminderDateTime) {
						updates.reminderDateTime = toGraphDate(reminderDateTime, effectiveTimeZone);
					}

					if (availableFrom) {
						updates.startDateTime = toGraphDate(availableFrom, effectiveTimeZone);
					} else if (clearAvailableFrom) {
						updates.startDateTime = null;
					}

					if (isReminderOn !== undefined) {
						updates.isReminderOn = isReminderOn;
					} else if (reminderDateTime) {
						// A reminder time without isReminderOn would never fire.
						updates.isReminderOn = true;
					}

					if (categories) {
						updates.categories = categories;
					}

					if (clearDueDate && !dueDateTime) {
						updates.dueDateTime = null;
					}

					if (clearReminder && !reminderDateTime) {
						updates.reminderDateTime = null;
						updates.isReminderOn = false;
					}

					const updatedTask = await client
						.api(`/me/todo/lists/${seg(listId)}/tasks/${seg(taskId)}`)
						.patch(updates);

					return {
						content: [
							{ text: usedListNote(resolved), type: "text" },
							{
								text: JSON.stringify(updatedTask, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error updating task: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Delete a task
		this.server.tool(
			"deleteTask",
			`Permanently delete a task. Prefer completeTask unless Mars explicitly asked to delete this item. Safety: confirmTitle must equal the task's current title, except in Agent Playground for items the same agent created. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				taskId: z.string().describe("The ID of the task to delete"),
				confirmTitle: z.string().optional().describe("Exact current title of the task, confirming the deletion. Required outside Agent Playground."),
				agent: z.string().optional().describe("Your agent name; in Agent Playground you may delete your own items without confirmTitle."),
			},
			async ({ listId: listIdArg, listName, taskId, confirmTitle, agent }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const listId = resolved.listId;
					const path = `/me/todo/lists/${seg(listId)}/tasks/${seg(taskId)}`;
					const task = await client.api(path).get();
					const listDisplayName = resolved.listName ?? (await client.api(`/me/todo/lists/${seg(listId)}`).get()).displayName;
					const owner = parseNotes(bodyText(task.body)).meta.agent;
					const ownPlaygroundItem =
						listDisplayName === PLAYGROUND_LIST_NAME && (!owner || (!!agent && owner.toLowerCase() === agent.toLowerCase()));
					if (!ownPlaygroundItem && confirmTitle !== task.title) {
						return {
							content: [
								{
									type: "text" as const,
									text: `Not deleted. To delete "${task.title}" from "${listDisplayName}", call again with confirmTitle set to its exact title. Only delete when Mars explicitly asked; otherwise use completeTask.${listDisplayName === PLAYGROUND_LIST_NAME && owner ? ` (This Agent Playground item belongs to agent "${owner}".)` : ""}`,
								},
							],
							isError: true,
						};
					}
					await client.api(path).delete();
					return {
						content: [
							{
								text: `Task "${task.title}" (${taskId}) deleted. ${usedListNote(resolved)}`,
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error deleting task: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Get a specific task
		this.server.tool(
			"getTask",
			`Get details of a specific task. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				taskId: z.string().describe("The ID of the task"),
			},
			async ({ listId: listIdArg, listName, taskId }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const listId = resolved.listId;
					const task = await client.api(`/me/todo/lists/${seg(listId)}/tasks/${seg(taskId)}`).get();
					return {
						content: [
							{ text: usedListNote(resolved), type: "text" },
							{
								text: JSON.stringify(task, null, 2),
								type: "text",
							},
							{ text: `Mars Brain view: ${JSON.stringify(marsBrainView(task))}`, type: "text" },
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error fetching task: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Delete a todo list
		this.server.tool(
			"deleteTodoList",
			"Permanently delete a todo list and ALL its tasks. Only when Mars explicitly asks. Core lists (Someday/Maybe, Actions, Projects, Agent Playground, Tasks, Groceries) can never be deleted by this tool. confirmDisplayName must equal the list's exact name.",
			{
				listId: z.string().describe("The ID of the todo list to delete"),
				confirmDisplayName: z.string().describe("Exact current name of the list, confirming the deletion"),
			},
			async ({ listId, confirmDisplayName }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const list = await client.api(`/me/todo/lists/${seg(listId)}`).get();
					if (PROTECTED_LISTS.includes(String(list.displayName).trim().toLowerCase()) || list.wellknownListName === "defaultList") {
						return { content: [{ type: "text" as const, text: `Refused: "${list.displayName}" is a protected list and cannot be deleted by agents.` }], isError: true };
					}
					if (confirmDisplayName !== list.displayName) {
						return { content: [{ type: "text" as const, text: `Not deleted: confirmDisplayName must exactly equal "${list.displayName}".` }], isError: true };
					}
					await client.api(`/me/todo/lists/${seg(listId)}`).delete();
					return {
						content: [
							{
								text: `Todo list ${listId} successfully deleted`,
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error deleting todo list: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// Update a todo list
		this.server.tool(
			"updateTodoList",
			"Update a todo task list",
			{
				listId: z.string().describe("The ID of the todo list"),
				displayName: z.string().describe("New name for the task list"),
			},
			async ({ listId, displayName }) => {
				const client = Client.init({
					authProvider: (done) => {
						done(null, this.props!.accessToken);
					},
				});

				try {
					const updatedList = await client
						.api(`/me/todo/lists/${seg(listId)}`)
						.patch({ displayName });

					return {
						content: [
							{
								text: JSON.stringify(updatedList, null, 2),
								type: "text",
							},
						],
					};
				} catch (error) {
					return {
						content: [
							{
								text: `Error updating todo list: ${error instanceof Error ? error.message : String(error)}`,
								type: "text",
							},
						],
						isError: true,
					};
				}
			},
		);

		// ---- Mars Brain v0.1 tools ----

		const graph = () =>
			Client.init({
				authProvider: (done) => {
					done(null, this.props!.accessToken);
				},
			});
		const userTz = () => this.env.DEFAULT_TIMEZONE || FALLBACK_TIMEZONE;
		const ok = (...texts: string[]) => ({
			content: texts.map((text) => ({ type: "text" as const, text })),
		});
		const fail = (prefix: string, error: unknown) => ({
			content: [
				{ type: "text" as const, text: `${prefix}: ${error instanceof Error ? error.message : String(error)}` },
			],
			isError: true,
		});

		/** All tasks across lists (optionally only some lists). Playground excluded unless asked. */
		const scanTasks = async (
			client: ReturnType<typeof graph>,
			opts: { listIds?: string[]; listNames?: string[]; includePlayground?: boolean },
		) => {
			const allLists = await getAllPages(client, "/me/todo/lists");
			const wantIds = opts.listIds?.length ? opts.listIds : undefined;
			const wantNames = opts.listNames?.length ? opts.listNames.map((n) => n.trim().toLowerCase()) : undefined;
			const lists = allLists.filter((l: any) => {
				if (wantIds || wantNames) {
					return (wantIds?.includes(l.id) ?? false) || (wantNames?.includes(String(l.displayName).trim().toLowerCase()) ?? false);
				}
				return opts.includePlayground || l.displayName !== PLAYGROUND_LIST_NAME;
			});
			if (wantNames) {
				const found = new Set(lists.map((l: any) => String(l.displayName).trim().toLowerCase()));
				const missing = wantNames.filter((n) => !found.has(n));
				if (missing.length) throw new Error(`List(s) not found: ${missing.join(", ")}. Use listTodoLists to see available lists.`);
			}
			const entries: Array<{ list: any; task: any }> = [];
			const truncatedLists: string[] = [];
			for (const list of lists) {
				const { items, truncated } = await collectPagesLarge(client, `/me/todo/lists/${seg(list.id)}/tasks`);
				if (truncated) truncatedLists.push(list.displayName);
				for (const task of items) entries.push({ list, task });
			}
			return { lists, entries, truncatedLists };
		};
		const truncationWarning = (lists: string[]) =>
			lists.length ? ` WARNING: incomplete, too many tasks to scan fully in: ${lists.join(", ")}.` : "";
		const compactTask = (list: any, task: any) => {
			const notes = parseNotes(bodyText(task.body)).notes.replace(/\s+/g, " ").trim();
			return {
				listId: list.id,
				listName: list.displayName,
				taskId: task.id,
				title: task.title,
				status: task.status,
				importance: task.importance,
				categories: task.categories,
				...marsBrainView(task),
				notesPreview: notes.length > 200 ? `${notes.slice(0, 200)}...` : notes,
			};
		};

		this.server.tool(
			"getProtocol",
			"Get the Mars Brain operating protocol (versioned JSON, authoritative): principles, list architecture, metadata convention, Agent Playground rules, morning/contextual/evening/weekly review rules, and evolution rules. Read it once per session before capturing, editing or reviewing.",
			{},
			async () => ok(JSON.stringify(protocol, null, 2)),
		);

		this.server.tool(
			"searchTasks",
			"Search and filter tasks across all lists (dynamic views for reviews, e.g. '20 minutes at my computer', 'errands', 'what is coming up'). Text query is optional; every word must appear in the title, notes or categories. Excludes completed tasks and the Agent Playground list unless asked. Read-only.",
			{
				query: z.string().optional().describe("Words to search for (optional)"),
				listIds: z.array(z.string()).optional().describe("Only these list IDs"),
				listNames: z.array(z.string()).optional().describe('Only these lists by name, e.g. ["Actions"]'),
				includeCompleted: z.boolean().optional().default(false).describe("Include completed tasks (default false)"),
				includePlayground: z.boolean().optional().default(false).describe("Include Agent Playground (default false; it is never part of personal reviews)"),
				itemType: z.enum(ITEM_TYPES).optional().describe("Only this metadata itemType"),
				context: z.string().optional().describe('Only tasks with this context, e.g. "computer" or "errands"'),
				energy: z.enum(ENERGY_LEVELS).optional().describe("Only this energy level"),
				owner: z.string().optional().describe("Only this owner (case-insensitive)"),
				area: z.string().optional().describe("Only this area (case-insensitive)"),
				projectId: z.string().optional().describe("Only actions of this project"),
				maxMinutes: z.number().int().min(1).optional().describe("Only tasks with estimatedMinutes at or below this"),
				availableNow: z.boolean().optional().describe("Only tasks whose availableFrom date is today or earlier (or unset)"),
				dueOnOrBefore: z.string().optional().describe("Only tasks with a deadline on or before this date (YYYY-MM-DD)"),
				maxResults: z.number().int().min(1).max(500).optional().default(50).describe("Maximum results (default 50)"),
			},
			async ({ query, listIds, listNames, includeCompleted, includePlayground, maxResults, ...filters }) => {
				try {
					const client = graph();
					const { lists, entries, truncatedLists } = await scanTasks(client, { listIds, listNames, includePlayground });
					const results: any[] = [];
					let total = 0;
					for (const { list, task } of entries) {
						if (!includeCompleted && task.status === "completed") continue;
						if (query?.trim() && !taskMatches(task, query)) continue;
						if (!matchesFilters(task, filters, userTz())) continue;
						total++;
						if (results.length < maxResults) results.push(compactTask(list, task));
					}
					return ok(
						`${total} match(es) across ${lists.length} list(s)${total > results.length ? `; showing first ${results.length}` : ""}.${truncationWarning(truncatedLists)}`,
						JSON.stringify(results, null, 2),
					);
				} catch (error) {
					return fail("Error searching tasks", error);
				}
			},
		);

		this.server.tool(
			"appendNote",
			`Append a timestamped note to a task's notes, keeping all existing notes and metadata. Use this instead of updateTask body to add context or evidence. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				taskId: z.string().describe("The ID of the task"),
				note: z.string().min(1).describe("Text to append"),
				agent: z.string().max(100).optional().describe("Optional: your agent name, recorded with the note"),
			},
			async ({ listId: listIdArg, listName, taskId, note, agent }) => {
				try {
					const client = graph();
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const path = `/me/todo/lists/${seg(resolved.listId)}/tasks/${seg(taskId)}`;
					const task = await client.api(path).get();
					const stamp = formatTimestamp(new Date(), userTz()) + (agent ? `, ${agent.replace(/[\r\n\]]/g, " ").trim()}` : "");
					const body =
						(task.body?.contentType ?? "text").toLowerCase() === "html"
							? appendToBody(task.body, note, stamp)
							: { content: appendEntry(task.body?.content ?? "", `[${stamp}] ${note}`), contentType: "text" as const };
					const updated = await client.api(path).patch({ body });
					return ok(usedListNote(resolved), JSON.stringify({ id: updated.id, title: updated.title, body: updated.body }, null, 2));
				} catch (error) {
					return fail("Error appending note", error);
				}
			},
		);

		const setStatus = (name: string, description: string, status: "completed" | "notStarted") =>
			this.server.tool(
				name,
				`${description} ${defaultListNote(defaultListName)}`,
				{
					listId: optionalListId,
					listName: optionalListName,
					taskId: z.string().describe("The ID of the task"),
				},
				async ({ listId: listIdArg, listName, taskId }) => {
					try {
						const client = graph();
						const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
						const updated = await client
							.api(`/me/todo/lists/${seg(resolved.listId)}/tasks/${seg(taskId)}`)
							.patch({ status });
						if (updated?.status !== status) {
							throw new Error(`Graph returned status "${updated?.status}" instead of "${status}"`);
						}
						return ok(
							usedListNote(resolved),
							JSON.stringify(
								{ id: updated.id, title: updated.title, status: updated.status, completedDateTime: updated.completedDateTime ?? null },
								null,
								2,
							),
						);
					} catch (error) {
						return fail(`Error in ${name}`, error);
					}
				},
			);
		setStatus("completeTask", "Mark a task completed. Notes and other fields are kept.", "completed");
		setStatus("reopenTask", "Reopen a completed task (status back to notStarted). Notes and other fields are kept.", "notStarted");

		this.server.tool(
			"updateMetadata",
			`Read-modify-write a task's Mars Brain metadata (itemType, projectId, area, owner, dependencies, estimatedMinutes, energy, agent) plus contexts and availableFrom. Human notes are never changed. Only set what is clearly true; never promote a possibility to an action or project without Mars's say-so. Returns the resulting metadata. ${defaultListNote(defaultListName)}`,
			{
				listId: optionalListId,
				listName: optionalListName,
				taskId: z.string().describe("The ID of the task"),
				...metaShape,
				clear: z.array(z.enum(META_KEYS as [keyof Meta, ...Array<keyof Meta>])).optional().describe("Metadata keys to remove"),
				contexts: z.array(z.string()).optional().describe('Replace the task\'s contexts (categories starting with "@"). Pass [] to remove all contexts.'),
				availableFrom: availableFromParam,
				clearAvailableFrom: z.boolean().optional().describe("Remove the availableFrom (startDateTime) date"),
			},
			async ({ listId: listIdArg, listName, taskId, clear, contexts, availableFrom, clearAvailableFrom, ...metaArgs }) => {
				try {
					const client = graph();
					const resolved = await resolveListId(client, listIdArg, defaultListName, listName);
					const path = `/me/todo/lists/${seg(resolved.listId)}/tasks/${seg(taskId)}`;
					const task = await client.api(path).get();
					const wasHtml = (task.body?.contentType ?? "text").toLowerCase() === "html";
					const { notes, meta } = parseNotes(bodyText(task.body));
					const nextMeta = mergeMeta(meta, pickMeta(metaArgs), clear ?? []);
					const updates: any = { body: { content: renderNotes(notes, nextMeta), contentType: "text" } };
					if (contexts) updates.categories = withContexts(task.categories, contexts);
					if (availableFrom) {
						updates.startDateTime = toGraphDate(availableFrom, userTz());
					} else if (clearAvailableFrom) {
						updates.startDateTime = null;
					}
					const updated = await client.api(path).patch(updates);
					return ok(
						`${usedListNote(resolved)}${wasHtml ? " Notes were stored as HTML and are now plain text (text and links kept, formatting dropped)." : ""}`,
						JSON.stringify({ id: updated.id, title: updated.title, ...marsBrainView(updated) }, null, 2),
					);
				} catch (error) {
					return fail("Error updating metadata", error);
				}
			},
		);

		this.server.tool(
			"moveTask",
			"Move a task to another list. Graph has no native move, so this copies the task (title, notes, metadata, status, importance, categories, due/start/reminder dates, recurrence, checklist steps, linked resources), verifies the copy field by field, and only then deletes the original. The task gets a NEW taskId (returned); projectId/dependency references in other tasks are updated. Tasks with file attachments are refused (move them in the To Do app). Source list: fromListId/fromListName or the default list.",
			{
				taskId: z.string().describe("The ID of the task to move"),
				fromListId: z.string().optional().describe("Source list ID"),
				fromListName: z.string().optional().describe(`Source list name${defaultListName ? ` (default "${defaultListName}")` : ""}`),
				toListId: z.string().optional().describe("Destination list ID"),
				toListName: z.string().optional().describe('Destination list name, e.g. "Actions"'),
			},
			async ({ taskId, fromListId, fromListName, toListId, toListName }) => {
				try {
					if (!toListId?.trim() && !toListName?.trim()) throw new Error("Specify the destination with toListId or toListName.");
					const client = graph();
					const from = await resolveListId(client, fromListId, defaultListName, fromListName);
					const to = await resolveListId(client, toListId, undefined, toListName);
					if (from.listId === to.listId) throw new Error("Source and destination are the same list.");
					const srcBase = `/me/todo/lists/${seg(from.listId)}/tasks/${seg(taskId)}`;
					const src = await client.api(srcBase).get();
					if (src.hasAttachments) {
						throw new Error(`"${src.title}" has file attachments, which cannot be copied safely. Nothing was changed. Move it in the Microsoft To Do app instead.`);
					}
					const srcChecklist = await getAllPages(client, `${srcBase}/checklistItems`);
					const srcLinks = await getAllPages(client, `${srcBase}/linkedResources`);

					const created = await client.api(`/me/todo/lists/${seg(to.listId)}/tasks`).post(buildCopyPayload(src));
					const dstBase = `/me/todo/lists/${seg(to.listId)}/tasks/${seg(created.id)}`;
					const rollback = async (why: string) => {
						await client.api(dstBase).delete().catch(() => undefined);
						return fail("Move aborted, original untouched", new Error(why));
					};
					try {
						for (const item of srcChecklist) {
							await client.api(`${dstBase}/checklistItems`).post({ displayName: item.displayName, isChecked: !!item.isChecked });
						}
						for (const link of srcLinks) {
							const l: any = { webUrl: link.webUrl, applicationName: link.applicationName, displayName: link.displayName };
							if (link.externalId) l.externalId = link.externalId;
							await client.api(`${dstBase}/linkedResources`).post(l);
						}
					} catch (e) {
						return rollback(`could not copy checklist/links: ${e instanceof Error ? e.message : String(e)}`);
					}

					const dst = await client.api(dstBase).get();
					const dstChecklist = await getAllPages(client, `${dstBase}/checklistItems`);
					const dstLinks = await getAllPages(client, `${dstBase}/linkedResources`);
					const problems = verifyCopy(
						src,
						dst,
						srcChecklist.map((c: any) => `${c.displayName}|${!!c.isChecked}`),
						dstChecklist.map((c: any) => `${c.displayName}|${!!c.isChecked}`),
						srcLinks.length,
						dstLinks.length,
					);
					if (problems.length) return rollback(`copy did not match the original (${problems.join(", ")})`);

					await client.api(srcBase).delete();

					let referencesUpdated = 0;
					let referenceNote = "";
					try {
						const { entries, truncatedLists } = await scanTasks(client, { includePlayground: true });
						const updates = referenceUpdates(entries.map((e) => ({ listId: e.list.id, task: e.task })), taskId, created.id);
						for (const u of updates) {
							await client.api(`/me/todo/lists/${seg(u.listId)}/tasks/${seg(u.taskId)}`).patch({ body: { content: u.notes, contentType: "text" } });
							referencesUpdated++;
						}
						referenceNote = truncationWarning(truncatedLists);
					} catch (e) {
						referenceNote = ` WARNING: could not update references to the old taskId (${e instanceof Error ? e.message : String(e)}). Replace ${taskId} with ${created.id} in other tasks' projectId/dependencies.`;
					}

					return ok(
						`Moved "${src.title}" from ${from.listName ? `"${from.listName}"` : from.listId} to ${to.listName ? `"${to.listName}"` : to.listId}. New taskId: ${created.id} (old: ${taskId}). ${referencesUpdated} reference(s) updated. Created date resets to now.${referenceNote}`,
						JSON.stringify({ oldTaskId: taskId, newTaskId: created.id, fromListId: from.listId, toListId: to.listId, referencesUpdated }, null, 2),
					);
				} catch (error) {
					return fail("Error moving task", error);
				}
			},
		);

		this.server.tool(
			"getProjectActions",
			"Get a project and all tasks whose metadata projectId points to it (any list except Agent Playground), with dependency status: which open actions are blocked by unfinished prerequisites and which are next actions. Use it for 'what projects have stalled' style questions. Read-only.",
			{
				projectId: z.string().describe("Task ID of the project (usually in the Projects list)"),
				includeCompleted: z.boolean().optional().default(false).describe("Include completed actions (default false)"),
			},
			async ({ projectId, includeCompleted }) => {
				try {
					const client = graph();
					const { entries, truncatedLists } = await scanTasks(client, { includePlayground: false });
					const byId = new Map(entries.map((e) => [e.task.id, e]));
					const project = byId.get(projectId);
					const actions = entries.filter((e) => parseNotes(bodyText(e.task.body)).meta.projectId === projectId);
					const rows = actions
						.filter((e) => includeCompleted || e.task.status !== "completed")
						.map((e) => {
							const deps = parseNotes(bodyText(e.task.body)).meta.dependencies ?? [];
							const blockedBy = deps.filter((d) => byId.get(d)?.task.status !== "completed");
							return { ...compactTask(e.list, e.task), blockedBy };
						});
					const open = actions.filter((e) => e.task.status !== "completed");
					const nextActions = rows.filter((r) => r.status !== "completed" && r.blockedBy.length === 0).map((r) => r.taskId);
					const lastActivity = actions
						.map((e) => e.task.lastModifiedDateTime)
						.concat(project ? [project.task.lastModifiedDateTime] : [])
						.filter(Boolean)
						.sort()
						.pop();
					return ok(
						`${project ? `Project "${project.task.title}" (${project.list.displayName}, ${project.task.status}).` : `No task with id ${projectId} found (actions may still reference it).`} ${open.length} open and ${actions.length - open.length} completed action(s); ${nextActions.length} next action(s) unblocked. Last activity: ${lastActivity ?? "unknown"}.${truncationWarning(truncatedLists)}`,
						JSON.stringify({ project: project ? compactTask(project.list, project.task) : null, nextActions, actions: rows }, null, 2),
					);
				} catch (error) {
					return fail("Error getting project actions", error);
				}
			},
		);

		this.server.tool(
			"proposeImprovement",
			`Save a Mars Brain system improvement proposal in the "${PLAYGROUND_LIST_NAME}" list (it must already exist; agents never create lists). Checks existing proposals first and, if similar ones exist, returns them instead of creating a duplicate; add evidence to an existing one with appendNote (listName "${PLAYGROUND_LIST_NAME}"), or set allowSimilar. Proposals need Mars's approval; never change code, schema, protocol or deployment yourself. Max one discretionary improvement per week (security fixes and restoring broken functionality are exempt). Prefer removing complexity. Don't turn ordinary conversations into system-design sessions.`,
			{
				title: z.string().min(1).describe("Short name for the improvement"),
				observedFriction: z.string().min(1).describe("Observed friction"),
				evidence: z.string().min(1).describe("Concrete evidence or examples"),
				estimatedFrequency: z.string().min(1).describe("Estimated frequency of the friction"),
				proposedImprovement: z.string().min(1).describe("Proposed improvement"),
				simplestAlternative: z.string().min(1).describe("Simplest alternative, including doing nothing"),
				estimatedSavings: z.string().min(1).describe("Estimated weekly time or cognitive effort saved"),
				complexityAndMaintenance: z.string().min(1).describe("Complexity and maintenance cost"),
				successCriterion: z.string().min(1).describe("Measurable success criterion"),
				isExempt: z.boolean().optional().describe("True only for a security fix or restoring broken functionality (exempt from the weekly limit)"),
				allowSimilar: z.boolean().optional().describe("Create even if similar proposals exist (default false)"),
				agent: z.string().max(100).optional().describe("Your agent name (informational)"),
			},
			async (p) => {
				try {
					const client = graph();
					const matches = await findListsByName(client, PLAYGROUND_LIST_NAME, true);
					if (matches.length !== 1) {
						throw new Error(
							matches.length === 0
								? `The "${PLAYGROUND_LIST_NAME}" list was not found. Agents do not create lists; ask Mars to create it.`
								: `${matches.length} lists are named "${PLAYGROUND_LIST_NAME}"; ask Mars to keep only one.`,
						);
					}
					const list = matches[0];
					const { items: existing } = await collectPagesLarge(client, `/me/todo/lists/${seg(list.id)}/tasks`);
					const proposals = existing.filter((t: any) => String(t.title ?? "").startsWith("Proposal:"));
					const similar = findSimilarProposals(
						proposals.map((t: any) => ({ ...t, body: { content: bodyText(t.body) } })),
						p.title,
						p.observedFriction,
					);
					if (similar.length && !p.allowSimilar) {
						return ok(
							`Not created: ${similar.length} similar proposal(s) already exist in "${PLAYGROUND_LIST_NAME}" (listId: ${list.id}). Add new evidence with appendNote (listName "${PLAYGROUND_LIST_NAME}", taskId below), or call again with allowSimilar=true if this is genuinely different.`,
							JSON.stringify(similar, null, 2),
						);
					}
					const notes = proposalBody(p, formatTimestamp(new Date(), userTz()), protocol.version);
					const task = await client.api(`/me/todo/lists/${seg(list.id)}/tasks`).post({
						title: `Proposal: ${p.title}`,
						body: { content: renderNotes(notes, { itemType: "idea", agent: p.agent }), contentType: "text" },
						categories: ["Mars Brain Proposal"],
					});
					return ok(
						`Proposal saved to "${PLAYGROUND_LIST_NAME}". listId: ${list.id}, taskId: ${task.id}. Awaiting Mars's approval.`,
					);
				} catch (error) {
					return fail("Error saving proposal", error);
				}
			},
		);
	}
}

// ---------------------------------------------------------------------------
// HTTP entry: rate limiting, owner-only MCP access, Entra token refresh.
// ---------------------------------------------------------------------------

class RefreshRequired extends Error {}

/** Seconds our MCP access token may live: until 5 min before the Graph token expires. */
function accessTokenTtl(expiresAt?: number): number {
	if (!expiresAt) return 3000;
	return Math.max(60, Math.floor((expiresAt - Date.now()) / 1000) - 300);
}

/** Props handed to the MCP session: never include the Entra refresh token. */
function sessionProps(props: Props): Props {
	const { refreshToken: _omit, ...rest } = props;
	return rest;
}

/** Reject MCP requests whose token belongs to anyone but the configured owner (fails closed). */
function ownerOnly(handler: { fetch: (req: Request, env: any, ctx: any) => Promise<Response> | Response }) {
	return {
		fetch(request: Request, env: Env, ctx: any) {
			if (!checkAllowed(ctx?.props?.id, env.ALLOWED_USER_ID).allowed) {
				return new Response(JSON.stringify({ error: "forbidden", error_description: "Not the configured owner" }), {
					status: 403,
					headers: { "Content-Type": "application/json" },
				});
			}
			return handler.fetch(request, env, ctx);
		},
	};
}

const mcpHandler = ownerOnly(EntraIDTodoMCP.serve("/mcp") as any);
const sseHandler = ownerOnly(EntraIDTodoMCP.serveSSE("/sse") as any);

function buildProvider(env: Env) {
	return new OAuthProvider({
		// NOTE - during the summer 2025, the SSE protocol was deprecated and replaced by the Streamable-HTTP protocol
		// https://developers.cloudflare.com/agents/model-context-protocol/transport/#mcp-server-with-authentication
		apiHandlers: {
			"/sse": sseHandler as any, // deprecated SSE protocol - use /mcp instead
			"/mcp": mcpHandler as any, // Streamable-HTTP protocol
		},
		authorizeEndpoint: "/authorize",
		clientRegistrationEndpoint: "/register",
		defaultHandler: EntraHandler as any,
		tokenEndpoint: "/token",
		tokenExchangeCallback: async ({ grantType, props, userId }) => {
			const current = props as Props;
			if (!checkAllowed(current?.id ?? userId, env.ALLOWED_USER_ID).allowed) {
				throw new RefreshRequired("not the configured owner");
			}
			if (grantType === "authorization_code") {
				return { accessTokenProps: sessionProps(current), accessTokenTTL: accessTokenTtl(current.accessTokenExpiresAt) };
			}
			if (!current.refreshToken) {
				// Grant issued before refresh support: force one clean reconnect.
				throw new RefreshRequired("grant has no Microsoft refresh token");
			}
			const [tokens, err] = await refreshUpstreamToken({
				client_id: env.ENTRA_CLIENT_ID,
				client_secret: env.ENTRA_CLIENT_SECRET,
				refresh_token: current.refreshToken,
				scope: ENTRA_SCOPE,
				tenant_id: env.ENTRA_TENANT_ID,
			});
			if (err) throw new RefreshRequired("Microsoft refresh failed");
			const newProps: Props = {
				...current,
				accessToken: tokens.access_token,
				refreshToken: tokens.refresh_token ?? current.refreshToken,
				accessTokenExpiresAt: Date.now() + (tokens.expires_in ?? 3600) * 1000,
			};
			return {
				newProps,
				accessTokenProps: sessionProps(newProps),
				accessTokenTTL: accessTokenTtl(newProps.accessTokenExpiresAt),
			};
		},
	});
}

const AUTH_PATHS = new Set(["/authorize", "/callback", "/register", "/token"]);

export default {
	async fetch(request: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
		const url = new URL(request.url);
		const ip = request.headers.get("cf-connecting-ip") ?? "unknown";
		const isMcp = url.pathname.startsWith("/mcp") || url.pathname.startsWith("/sse");
		const limiter = AUTH_PATHS.has(url.pathname) ? env.AUTH_RATE_LIMITER : isMcp ? env.MCP_RATE_LIMITER : undefined;
		if (limiter) {
			const { success } = await limiter.limit({ key: `${isMcp ? "mcp" : url.pathname}:${ip}` });
			if (!success) {
				return new Response(JSON.stringify({ error: "rate_limited" }), {
					status: 429,
					headers: { "Content-Type": "application/json", "Retry-After": "60" },
				});
			}
		}
		try {
			return await buildProvider(env).fetch(request, env, ctx);
		} catch (e) {
			if (e instanceof RefreshRequired && url.pathname === "/token") {
				console.warn("Token refresh refused:", e.message);
				return new Response(
					JSON.stringify({ error: "invalid_grant", error_description: "Please reconnect (sign in again)." }),
					{ status: 400, headers: { "Content-Type": "application/json" } },
				);
			}
			throw e;
		}
	},
};
