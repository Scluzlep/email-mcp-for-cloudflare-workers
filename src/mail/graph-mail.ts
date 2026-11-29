import type { DraftInput } from "./mime";
import type { SearchInput } from "./native-imap";
import { configuredSender, isAccountAddress } from "./sender";
import type { MailAccount, MessageUid } from "./types";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const SUMMARY_SELECT =
	"id,internetMessageId,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,flag,internetMessageHeaders";

interface GraphEmailAddress {
	name?: string;
	address?: string;
}

interface GraphRecipient {
	emailAddress?: GraphEmailAddress;
}

interface GraphHeader {
	name?: string;
	value?: string;
}

interface GraphAttachment {
	id?: string;
	name?: string;
	contentType?: string;
	size?: number;
	isInline?: boolean;
	contentId?: string;
	contentBytes?: string;
}

interface GraphMessage {
	id: string;
	internetMessageId?: string;
	conversationId?: string;
	subject?: string;
	from?: GraphRecipient;
	toRecipients?: GraphRecipient[];
	ccRecipients?: GraphRecipient[];
	bccRecipients?: GraphRecipient[];
	receivedDateTime?: string;
	sentDateTime?: string;
	isRead?: boolean;
	isDraft?: boolean;
	flag?: { flagStatus?: string };
	body?: { contentType?: string; content?: string };
	bodyPreview?: string;
	internetMessageHeaders?: GraphHeader[];
	attachments?: GraphAttachment[];
}

interface GraphFolder {
	id: string;
	displayName: string;
	wellKnownName?: string;
	totalItemCount?: number;
	unreadItemCount?: number;
}

interface GraphListResponse<T> {
	value: T[];
	"@odata.count"?: number;
	"@odata.nextLink"?: string;
}

export class GraphMailClient {
	constructor(private account: MailAccount) {}

	async testConnection() {
		await this.request<GraphListResponse<GraphFolder>>(
			"/me/mailFolders?$top=10&$select=id,displayName",
		);
		return {
			connected: true,
			accountId: this.account.id,
			email: this.account.email,
			capabilities: ["MICROSOFT_GRAPH", "MAIL_READWRITE", "MAIL_SEND"],
			smtpConfigured: true,
			smtpConnected: true,
		};
	}

	async listFolders() {
		const folders = await this.listFoldersRaw();
		return folders.map((folder) => ({
			path: folder.displayName,
			name: folder.displayName,
			flags: folderFlags(folder),
		}));
	}

	async mailboxStatus(folder: string) {
		const folderId = await this.resolveFolderId(folder);
		const data = await this.request<GraphFolder>(
			`/me/mailFolders/${encodeURIComponent(folderId)}?$select=id,displayName,totalItemCount,unreadItemCount`,
		);
		return {
			folder,
			messages: data.totalItemCount ?? 0,
			unseen: data.unreadItemCount ?? 0,
			recent: 0,
		};
	}

	async search(input: SearchInput) {
		const folderId = await this.resolveFolderId(input.folder);
		const sortOrder = input.sortOrder ?? "newest";
		const offset = input.offset ?? 0;
		const kqlTerms = buildKqlTerms(input);

		if (kqlTerms.length > 0) {
			const top = Math.min(Math.max(offset + input.limit + 25, 50), 250);
			const params = new URLSearchParams({
				$select: SUMMARY_SELECT,
				$search: `"${kqlTerms.join(" ")}"`,
				$top: String(top),
			});
			const data = await this.request<GraphListResponse<GraphMessage>>(
				`/me/mailFolders/${encodeURIComponent(folderId)}/messages?${params.toString()}`,
				{ headers: { ConsistencyLevel: "eventual" } },
			);
			const filtered = data.value
				.filter((msg) => matchesStructuredFilters(msg, input))
				.sort((left, right) => compareGraphMessages(left, right, sortOrder));
			return {
				messages: filtered
					.slice(offset, offset + input.limit)
					.map((msg) => toSummary(this.account.id, input.folder, msg)),
				total: filtered.length,
			};
		}

		const filters = buildODataFilters(input);
		const params = new URLSearchParams({
			$select: SUMMARY_SELECT,
			$orderby: `receivedDateTime ${sortOrder === "oldest" ? "asc" : "desc"}`,
			$top: String(input.limit),
			$skip: String(offset),
			$count: "true",
		});
		if (filters.length > 0) params.set("$filter", filters.join(" and "));
		const data = await this.request<GraphListResponse<GraphMessage>>(
			`/me/mailFolders/${encodeURIComponent(folderId)}/messages?${params.toString()}`,
			{ headers: { ConsistencyLevel: "eventual" } },
		);
		return {
			messages: data.value.map((msg) => toSummary(this.account.id, input.folder, msg)),
			total: data["@odata.count"] ?? data.value.length,
		};
	}

	async getThread(folder: string, uid: MessageUid, limit: number) {
		const original = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(String(uid))}?$select=id,conversationId,internetMessageId`,
		);
		const conversationId = original.conversationId;
		if (!conversationId)
			throw new Error(`Message ${String(uid)} has no conversationId`);
		const params = new URLSearchParams({
			$filter: `conversationId eq '${escapeOData(conversationId)}'`,
			$select: SUMMARY_SELECT,
			$top: String(Math.min(limit, 100)),
		});
		const data = await this.request<GraphListResponse<GraphMessage>>(
			`/me/messages?${params.toString()}`,
		);
		const sorted = [...data.value].sort((left, right) =>
			compareGraphMessages(left, right, "oldest"),
		);
		const messages = sorted.map((msg) => toSummary(this.account.id, folder, msg));
		return {
			folder,
			threadId: conversationId,
			rootMessageId: messages[0]?.messageId ?? original.internetMessageId ?? conversationId,
			total: messages.length,
			truncated: Boolean(data["@odata.nextLink"]) || messages.length >= limit,
			messages,
		};
	}

	async getMessage(uid: MessageUid) {
		const msg = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(String(uid))}?$select=id,internetMessageId,conversationId,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,flag,body,bodyPreview,internetMessageHeaders&$expand=attachments($select=id,name,contentType,size,isInline,contentId)`,
		);
		const headers = headerMap(msg.internetMessageHeaders);
		const references = parseMessageIds(headers.references);
		const inReplyTo = headers["in-reply-to"];
		const isHtml = msg.body?.contentType?.toLowerCase() === "html";
		const html = isHtml ? msg.body?.content : undefined;
		const text = isHtml
			? stripHtml(msg.body?.content ?? "") || msg.bodyPreview
			: msg.body?.content ?? msg.bodyPreview;
		return {
			accountId: this.account.id,
			uid: msg.id,
			messageId: msg.internetMessageId,
			inReplyTo,
			references,
			threadId: msg.conversationId ?? references[0] ?? inReplyTo ?? msg.internetMessageId,
			subject: msg.subject,
			from: formatRecipient(msg.from),
			to: formatRecipients(msg.toRecipients) || undefined,
			cc: formatRecipients(msg.ccRecipients) || undefined,
			date: msg.receivedDateTime ?? msg.sentDateTime,
			text,
			html,
			attachments: (msg.attachments ?? []).map((item, attachmentIndex) => ({
				attachmentIndex,
				filename: item.name,
				contentType: item.contentType ?? "application/octet-stream",
				size: item.size ?? 0,
			})),
			flags: messageFlags(msg),
		};
	}

	async getAttachment(folder: string, uid: MessageUid, attachmentIndex: number) {
		const data = await this.request<GraphListResponse<GraphAttachment>>(
			`/me/messages/${encodeURIComponent(String(uid))}/attachments`,
		);
		const attachment = data.value[attachmentIndex];
		if (!attachment)
			throw new Error(
				`Attachment index ${attachmentIndex} was not found on message ${String(uid)}`,
			);
		if (!attachment.contentBytes)
			throw new Error(
				`Attachment index ${attachmentIndex} does not contain inline file content`,
			);
		return {
			accountId: this.account.id,
			folder,
			uid: String(uid),
			attachmentIndex,
			filename: attachment.name,
			contentType: attachment.contentType ?? "application/octet-stream",
			size: attachment.size ?? 0,
			contentId: attachment.contentId,
			contentBase64: attachment.contentBytes,
		};
	}

	async mark(
		uid: MessageUid | MessageUid[],
		states: { seen?: boolean; flagged?: boolean },
	) {
		const body: Record<string, unknown> = {};
		if (states.seen !== undefined) body.isRead = states.seen;
		if (states.flagged !== undefined)
			body.flag = { flagStatus: states.flagged ? "flagged" : "notFlagged" };
		for (const id of toUidList(uid)) {
			await this.request(`/me/messages/${encodeURIComponent(id)}`, {
				method: "PATCH",
				body: JSON.stringify(body),
			});
		}
	}

	async move(uid: MessageUid | MessageUid[], targetFolder: string) {
		const destinationId = await this.resolveFolderId(targetFolder);
		for (const id of toUidList(uid)) {
			await this.request(`/me/messages/${encodeURIComponent(id)}/move`, {
				method: "POST",
				body: JSON.stringify({ destinationId }),
			});
		}
	}

	async archive(folder: string, uid: MessageUid | MessageUid[]) {
		await this.move(uid, "archive");
		return { folder: "Archive" };
	}

	async trash(folder: string, uid: MessageUid | MessageUid[]) {
		await this.move(uid, "deleteditems");
		return { folder: "Deleted Items" };
	}

	async delete(uid: MessageUid | MessageUid[]) {
		for (const id of toUidList(uid)) {
			await this.request(`/me/messages/${encodeURIComponent(id)}`, {
				method: "DELETE",
			});
		}
	}

	async createDraft(
		input: Omit<DraftInput, "to" | "subject"> & {
			from?: string;
			to?: string | string[];
			subject?: string;
			replyToMessage?: {
				folder: string;
				uid: MessageUid;
				replyAll?: boolean;
				quoteOriginal?: boolean;
			};
		},
		from: string,
	) {
		let draft: GraphMessage;
		if (input.replyToMessage) {
			const action = input.replyToMessage.replyAll ? "createReplyAll" : "createReply";
			draft = await this.request<GraphMessage>(
				`/me/messages/${encodeURIComponent(String(input.replyToMessage.uid))}/${action}`,
				{ method: "POST", body: JSON.stringify({}) },
			);
			const patch: Record<string, unknown> = { from: toGraphRecipient(from) };
			if (input.to) {
				patch.toRecipients = toGraphRecipients(input.to);
			} else if (draft.toRecipients?.length) {
				const filtered = draft.toRecipients.filter(
					(recipient) =>
						recipient.emailAddress?.address &&
						!isAccountAddress(this.account, recipient.emailAddress.address),
				);
				if (filtered.length > 0) patch.toRecipients = filtered;
			}
			if (input.cc !== undefined) patch.ccRecipients = toGraphRecipients(input.cc);
			if (input.bcc !== undefined) patch.bccRecipients = toGraphRecipients(input.bcc);
			if (input.replyTo !== undefined) patch.replyTo = toGraphRecipients(input.replyTo);
			if (input.subject !== undefined) patch.subject = input.subject;
			patch.body = buildReplyBody(
				input.text,
				input.html,
				input.replyToMessage.quoteOriginal === false ? undefined : draft.body,
			);
			draft = await this.request<GraphMessage>(
				`/me/messages/${encodeURIComponent(draft.id)}`,
				{ method: "PATCH", body: JSON.stringify(patch) },
			);
		} else {
			if (!input.to) throw new Error("Provide to or replyToMessage");
			if (input.subject === undefined) throw new Error("Provide subject for a new draft");
			const payload: Record<string, unknown> = {
				subject: input.subject,
				from: toGraphRecipient(from),
				toRecipients: toGraphRecipients(input.to),
				body: buildGraphBody(input.text, input.html),
			};
			if (input.cc) payload.ccRecipients = toGraphRecipients(input.cc);
			if (input.bcc) payload.bccRecipients = toGraphRecipients(input.bcc);
			if (input.replyTo) payload.replyTo = toGraphRecipients(input.replyTo);
			draft = await this.request<GraphMessage>("/me/messages", {
				method: "POST",
				body: JSON.stringify(payload),
			});
		}

		if (input.attachments?.length) await this.addAttachments(draft.id, input.attachments);
		return {
			accountId: this.account.id,
			folder: "Drafts",
			uid: draft.id,
			messageId: draft.internetMessageId ?? "",
			from,
		};
	}

	async createForwardDraft(
		input: {
			folder: string;
			uid: MessageUid;
			to: string | string[];
			cc?: string | string[];
			bcc?: string | string[];
			replyTo?: string;
			subject?: string;
			text?: string;
			html?: string;
			includeAttachments?: boolean;
		},
		from: string,
	) {
		let draft = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(String(input.uid))}/createForward`,
			{ method: "POST", body: JSON.stringify({}) },
		);
		if (input.includeAttachments === false) await this.clearAttachments(draft.id);
		const patch: Record<string, unknown> = {
			from: toGraphRecipient(from),
			toRecipients: toGraphRecipients(input.to),
		};
		if (input.cc !== undefined) patch.ccRecipients = toGraphRecipients(input.cc);
		if (input.bcc !== undefined) patch.bccRecipients = toGraphRecipients(input.bcc);
		if (input.replyTo !== undefined) patch.replyTo = toGraphRecipients(input.replyTo);
		if (input.subject !== undefined) patch.subject = input.subject;
		if (input.text !== undefined || input.html !== undefined)
			patch.body = buildReplyBody(input.text, input.html, draft.body);
		draft = await this.request<GraphMessage>(`/me/messages/${encodeURIComponent(draft.id)}`, {
			method: "PATCH",
			body: JSON.stringify(patch),
		});
		return {
			accountId: this.account.id,
			folder: "Drafts",
			uid: draft.id,
			messageId: draft.internetMessageId ?? "",
			from,
		};
	}

	async editDraft(input: {
		from?: string;
		folder: string;
		uid: MessageUid;
		to?: string | string[];
		cc?: string | string[];
		bcc?: string | string[];
		replyTo?: string;
		subject?: string;
		text?: string;
		html?: string;
		attachments?: DraftInput["attachments"];
	}) {
		const id = String(input.uid);
		const existing = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(id)}?$select=id,isDraft,from,internetMessageId`,
		);
		if (!existing.isDraft) throw new Error(`Message ${id} is not a draft`);
		const from = configuredSender(
			this.account,
			input.from ?? existing.from?.emailAddress?.address ?? this.account.defaultFrom,
		);
		const patch: Record<string, unknown> = { from: toGraphRecipient(from) };
		if (input.to !== undefined) patch.toRecipients = toGraphRecipients(input.to);
		if (input.cc !== undefined) patch.ccRecipients = toGraphRecipients(input.cc);
		if (input.bcc !== undefined) patch.bccRecipients = toGraphRecipients(input.bcc);
		if (input.replyTo !== undefined) patch.replyTo = toGraphRecipients(input.replyTo);
		if (input.subject !== undefined) patch.subject = input.subject;
		if (input.text !== undefined || input.html !== undefined)
			patch.body = buildGraphBody(input.text, input.html);
		const updated = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(id)}`,
			{ method: "PATCH", body: JSON.stringify(patch) },
		);
		if (input.attachments !== undefined) {
			await this.clearAttachments(id);
			if (input.attachments.length > 0) await this.addAttachments(id, input.attachments);
		}
		return {
			accountId: this.account.id,
			replaced: { folder: input.folder, uid: id },
			folder: input.folder,
			uid: updated.id,
			messageId: updated.internetMessageId ?? existing.internetMessageId ?? "",
			from,
		};
	}

	async sendDraft(folder: string, uid: MessageUid) {
		const id = String(uid);
		const draft = await this.request<GraphMessage>(
			`/me/messages/${encodeURIComponent(id)}?$select=id,isDraft,internetMessageId,from,toRecipients,ccRecipients,bccRecipients`,
		);
		if (!draft.isDraft) throw new Error(`Message ${id} is not a draft`);
		const from = configuredSender(
			this.account,
			draft.from?.emailAddress?.address ?? this.account.defaultFrom ?? this.account.email,
		);
		const recipients = [
			...(draft.toRecipients ?? []),
			...(draft.ccRecipients ?? []),
			...(draft.bccRecipients ?? []),
		]
			.map((recipient) => recipient.emailAddress?.address?.trim())
			.filter((address): address is string => Boolean(address));
		if (recipients.length === 0) throw new Error("Draft has no recipients");
		await this.request(`/me/messages/${encodeURIComponent(id)}/send`, { method: "POST" });
		return {
			messageId: draft.internetMessageId,
			from,
			accepted: [...new Set(recipients)],
			rejected: [] as string[],
			accountId: this.account.id,
			folder,
			uid: id,
			sentSaved: true,
			sentFolder: "Sent Items",
			draftDeleted: true,
		};
	}

	private async addAttachments(
		messageId: string,
		attachments: NonNullable<DraftInput["attachments"]>,
	) {
		for (const attachment of attachments) {
			await this.request(`/me/messages/${encodeURIComponent(messageId)}/attachments`, {
				method: "POST",
				body: JSON.stringify({
					"@odata.type": "#microsoft.graph.fileAttachment",
					name: attachment.filename,
					contentType: attachment.contentType,
					contentBytes: attachment.contentBase64.replace(/\s+/g, ""),
				}),
			});
		}
	}

	private async clearAttachments(messageId: string) {
		const existing = await this.request<GraphListResponse<GraphAttachment>>(
			`/me/messages/${encodeURIComponent(messageId)}/attachments?$select=id`,
		);
		for (const attachment of existing.value) {
			if (!attachment.id) continue;
			await this.request(
				`/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachment.id)}`,
				{ method: "DELETE" },
			);
		}
	}

	private async listFoldersRaw(): Promise<GraphFolder[]> {
		const folders: GraphFolder[] = [];
		let nextPath: string | undefined =
			"/me/mailFolders?$top=100&$select=id,displayName,wellKnownName,totalItemCount,unreadItemCount";
		for (let page = 0; page < 5 && nextPath; page++) {
			const data: GraphListResponse<GraphFolder> =
				await this.request<GraphListResponse<GraphFolder>>(nextPath);
			folders.push(...data.value);
			nextPath = data["@odata.nextLink"]?.startsWith(GRAPH_BASE)
				? data["@odata.nextLink"].slice(GRAPH_BASE.length)
				: undefined;
		}
		return folders;
	}

	private async resolveFolderId(folder: string): Promise<string> {
		const trimmed = folder.trim();
		const wellKnown: Record<string, string> = {
			inbox: "inbox",
			drafts: "drafts",
			draft: "drafts",
			sent: "sentitems",
			"sent items": "sentitems",
			"sent mail": "sentitems",
			"sent messages": "sentitems",
			sentitems: "sentitems",
			trash: "deleteditems",
			"deleted items": "deleteditems",
			deleteditems: "deleteditems",
			archive: "archive",
			archives: "archive",
			junk: "junkemail",
			"junk email": "junkemail",
			junkemail: "junkemail",
			spam: "junkemail",
		};
		const mapped = wellKnown[trimmed.toLowerCase()];
		if (mapped) return mapped;
		const folders = await this.listFoldersRaw();
		const match = folders.find(
			(candidate) =>
				candidate.id === trimmed ||
				candidate.displayName.toLowerCase() === trimmed.toLowerCase(),
		);
		if (!match) throw new Error(`Folder "${folder}" not found`);
		return match.id;
	}

	private accessToken(): string {
		if (this.account.auth.type !== "oauth2" || !this.account.auth.accessToken)
			throw new Error("Microsoft Graph transport requires OAuth 2.0 authentication");
		return this.account.auth.accessToken;
	}

	private async request<T = void>(
		path: string,
		init: RequestInit & { headers?: Record<string, string> } = {},
	): Promise<T> {
		const headers: Record<string, string> = {
			Authorization: `Bearer ${this.accessToken()}`,
			Accept: "application/json",
			...(init.body ? { "Content-Type": "application/json" } : {}),
			...init.headers,
		};
		const response = await fetch(`${GRAPH_BASE}${path}`, { ...init, headers });
		if (!response.ok) {
			const detail = (await response.text().catch(() => "")).slice(0, 300);
			throw new Error(`Microsoft Graph API failed (${response.status}): ${detail}`);
		}
		if (response.status === 204 || response.status === 202) return undefined as T;
		const text = await response.text();
		return text ? (JSON.parse(text) as T) : (undefined as T);
	}
}

function toUidList(uid: MessageUid | MessageUid[]): string[] {
	const items = [...new Set((Array.isArray(uid) ? uid : [uid]).map(String))];
	if (items.length === 0) throw new Error("At least one message UID is required");
	return items;
}

function folderFlags(folder: GraphFolder): string[] {
	const key = (folder.wellKnownName ?? folder.displayName).toLowerCase();
	if (key === "inbox") return ["\\Inbox"];
	if (key === "drafts" || key === "draft") return ["\\Drafts"];
	if (key === "sentitems" || key === "sent items" || key === "sent") return ["\\Sent"];
	if (key === "deleteditems" || key === "deleted items" || key === "trash") return ["\\Trash"];
	if (key === "archive" || key === "archives") return ["\\Archive"];
	if (key === "junkemail" || key === "junk email" || key === "junk") return ["\\Junk"];
	return [];
}

function messageFlags(msg: GraphMessage): string[] {
	const flags: string[] = [];
	if (msg.isRead) flags.push("\\Seen");
	if (msg.flag?.flagStatus === "flagged") flags.push("\\Flagged");
	if (msg.isDraft) flags.push("\\Draft");
	return flags;
}

function headerMap(headers?: GraphHeader[]): Record<string, string> {
	const result: Record<string, string> = {};
	for (const header of headers ?? []) {
		if (header.name && header.value !== undefined)
			result[header.name.toLowerCase()] = header.value;
	}
	return result;
}

function parseMessageIds(value?: string): string[] {
	if (!value) return [];
	const bracketed = value.match(/<[^<>\r\n]+>/g);
	return bracketed?.length ? bracketed : value.trim().split(/\s+/).filter(Boolean);
}

function formatRecipient(recipient?: GraphRecipient): string {
	const address = recipient?.emailAddress?.address?.trim() ?? "";
	const name = recipient?.emailAddress?.name?.trim() ?? "";
	if (!address) return name;
	return name && name.toLowerCase() !== address.toLowerCase() ? `${name} <${address}>` : address;
}

function formatRecipients(recipients?: GraphRecipient[]): string {
	return (recipients ?? []).map(formatRecipient).filter(Boolean).join(", ");
}

function toSummary(accountId: string, folder: string, msg: GraphMessage) {
	const headers = headerMap(msg.internetMessageHeaders);
	const references = parseMessageIds(headers.references);
	const inReplyTo = headers["in-reply-to"];
	return {
		accountId,
		folder,
		uid: msg.id,
		messageId: msg.internetMessageId,
		inReplyTo,
		references,
		threadId: msg.conversationId ?? references[0] ?? inReplyTo ?? msg.internetMessageId,
		subject: msg.subject ?? "",
		from: formatRecipient(msg.from),
		to: formatRecipients(msg.toRecipients),
		cc: formatRecipients(msg.ccRecipients),
		date: msg.receivedDateTime ?? msg.sentDateTime,
		flags: messageFlags(msg),
	};
}

function toGraphRecipient(address: string): GraphRecipient {
	const match = address.trim().match(/^(.*?)\s*<([^<>]+)>$/);
	if (match) {
		const name = match[1].trim().replace(/^"|"$/g, "");
		return {
			emailAddress: {
				address: match[2].trim(),
				...(name ? { name } : {}),
			},
		};
	}
	return { emailAddress: { address: address.trim() } };
}

function toGraphRecipients(value: string | string[]): GraphRecipient[] {
	return (Array.isArray(value) ? value : [value])
		.map((entry) => entry.trim())
		.filter(Boolean)
		.map(toGraphRecipient);
}

function buildGraphBody(text?: string, html?: string) {
	if (html !== undefined) return { contentType: "HTML", content: html };
	return { contentType: "Text", content: text ?? "" };
}

function buildReplyBody(
	text: string | undefined,
	html: string | undefined,
	existing?: { contentType?: string; content?: string },
) {
	if (!existing?.content) return buildGraphBody(text, html);
	if (html !== undefined) {
		return { contentType: "HTML", content: `${html}<br><br>${existing.content}` };
	}
	if (text !== undefined) {
		if (existing.contentType?.toLowerCase() === "html") {
			const escaped = escapeHtml(text).replace(/\r?\n/g, "<br>");
			return { contentType: "HTML", content: `<p>${escaped}</p>${existing.content}` };
		}
		return { contentType: "Text", content: `${text}\n\n${existing.content}` };
	}
	return existing;
}

function buildKqlTerms(input: SearchInput): string[] {
	const terms: string[] = [];
	const quoteKql = (value: string) => value.replace(/"/g, '\\"');
	if (input.from) terms.push(`from:${quoteKql(input.from)}`);
	if (input.to) terms.push(`to:${quoteKql(input.to)}`);
	if (input.cc) terms.push(`cc:${quoteKql(input.cc)}`);
	if (input.bcc) terms.push(`bcc:${quoteKql(input.bcc)}`);
	if (input.subject) terms.push(`subject:${quoteKql(input.subject)}`);
	if (input.body) terms.push(`body:${quoteKql(input.body)}`);
	if (input.text) terms.push(quoteKql(input.text));
	return terms;
}

function buildODataFilters(input: SearchInput): string[] {
	const filters: string[] = [];
	if (input.seen === "seen") filters.push("isRead eq true");
	if (input.seen === "unseen") filters.push("isRead eq false");
	if (input.flagged === "flagged") filters.push("flag/flagStatus eq 'flagged'");
	if (input.flagged === "unflagged") filters.push("flag/flagStatus ne 'flagged'");
	if (input.draft === "draft") filters.push("isDraft eq true");
	if (input.draft === "not_draft") filters.push("isDraft eq false");
	if (input.messageId) filters.push(`internetMessageId eq '${escapeOData(input.messageId)}'`);
	if (input.since) filters.push(`receivedDateTime ge ${isoDateStart(input.since)}`);
	if (input.before) filters.push(`receivedDateTime lt ${isoDateStart(input.before)}`);
	if (input.on) {
		const start = isoDateStart(input.on);
		const next = isoNextDay(input.on);
		filters.push(`receivedDateTime ge ${start} and receivedDateTime lt ${next}`);
	}
	if (input.sentSince) filters.push(`sentDateTime ge ${isoDateStart(input.sentSince)}`);
	if (input.sentBefore) filters.push(`sentDateTime lt ${isoDateStart(input.sentBefore)}`);
	return filters;
}

function matchesStructuredFilters(msg: GraphMessage, input: SearchInput): boolean {
	if (input.seen === "seen" && !msg.isRead) return false;
	if (input.seen === "unseen" && msg.isRead) return false;
	if (input.flagged === "flagged" && msg.flag?.flagStatus !== "flagged") return false;
	if (input.flagged === "unflagged" && msg.flag?.flagStatus === "flagged") return false;
	if (input.draft === "draft" && !msg.isDraft) return false;
	if (input.draft === "not_draft" && msg.isDraft) return false;
	if (input.messageId && !msg.internetMessageId?.includes(input.messageId)) return false;
	const received = msg.receivedDateTime ? Date.parse(msg.receivedDateTime) : Number.NaN;
	if (input.since && Number.isFinite(received) && received < Date.parse(isoDateStart(input.since)))
		return false;
	if (
		input.before &&
		Number.isFinite(received) &&
		received >= Date.parse(isoDateStart(input.before))
	)
		return false;
	if (input.on && Number.isFinite(received)) {
		if (
			received < Date.parse(isoDateStart(input.on)) ||
			received >= Date.parse(isoNextDay(input.on))
		)
			return false;
	}
	return true;
}

function compareGraphMessages(
	left: GraphMessage,
	right: GraphMessage,
	sortOrder: "newest" | "oldest",
): number {
	const leftTime = Date.parse(left.receivedDateTime ?? left.sentDateTime ?? "") || 0;
	const rightTime = Date.parse(right.receivedDateTime ?? right.sentDateTime ?? "") || 0;
	return sortOrder === "newest" ? rightTime - leftTime : leftTime - rightTime;
}

function isoDateStart(value: string): string {
	const date = new Date(value);
	if (Number.isNaN(date.valueOf())) throw new Error(`Invalid date: ${value}`);
	return date.toISOString();
}

function isoNextDay(value: string): string {
	const date = new Date(value);
	if (Number.isNaN(date.valueOf())) throw new Error(`Invalid date: ${value}`);
	date.setUTCDate(date.getUTCDate() + 1);
	return date.toISOString();
}

function escapeOData(value: string): string {
	return value.replace(/'/g, "''");
}

function stripHtml(value: string): string {
	return value
		.replace(/<style[\s\S]*?<\/style>/gi, " ")
		.replace(/<script[\s\S]*?<\/script>/gi, " ")
		.replace(/<[^>]+>/g, " ")
		.replace(/\s+/g, " ")
		.trim();
}

function escapeHtml(value: string): string {
	return value.replace(
		/[&<>"']/g,
		(character) =>
			({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" })[character]!,
	);
}
