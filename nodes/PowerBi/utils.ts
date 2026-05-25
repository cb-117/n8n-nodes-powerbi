export const DEFAULT_POWER_BI_API_BASE_URL = 'https://api.powerbi.com/v1.0/myorg';

export type JsonRecord = Record<string, unknown>;

export function normalizeBaseUrl(value: unknown): string {
	const rawValue = typeof value === 'string' && value.trim() ? value.trim() : DEFAULT_POWER_BI_API_BASE_URL;

	if (!/^https:\/\//i.test(rawValue)) {
		throw new Error('Power BI API Base URL must start with https://');
	}

	return rawValue.replace(/\/+$/, '');
}

export function normalizeAuthorityHost(value: unknown): string {
	const rawValue =
		typeof value === 'string' && value.trim() ? value.trim() : 'https://login.microsoftonline.com';

	if (!/^https:\/\//i.test(rawValue)) {
		throw new Error('Authority Host must start with https://');
	}

	return rawValue.replace(/\/+$/, '');
}

export function encodePathSegment(value: unknown, label: string): string {
	if (typeof value !== 'string' || !value.trim()) {
		throw new Error(`${label} is required`);
	}

	return encodeURIComponent(value.trim());
}

export function buildWorkspacePath(workspaceId: string, suffix = ''): string {
	return `/groups/${encodePathSegment(workspaceId, 'Workspace ID')}${suffix}`;
}

export function buildDatasetPath(workspaceId: string, datasetId: string, suffix = ''): string {
	return buildWorkspacePath(workspaceId, `/datasets/${encodePathSegment(datasetId, 'Dataset ID')}${suffix}`);
}

export function normalizePowerBiEndpoint(endpoint: string, baseUrl = DEFAULT_POWER_BI_API_BASE_URL): string {
	const trimmedEndpoint = endpoint.trim();

	if (!trimmedEndpoint) {
		throw new Error('Endpoint is required');
	}

	const normalizedBaseUrl = normalizeBaseUrl(baseUrl);
	const withoutBaseUrl = trimmedEndpoint.startsWith(normalizedBaseUrl)
		? trimmedEndpoint.slice(normalizedBaseUrl.length)
		: trimmedEndpoint;

	const withoutApiRoot = withoutBaseUrl.replace(/^https:\/\/[^/]+\/v1\.0\/myorg/i, '');
	const normalizedEndpoint = withoutApiRoot.startsWith('/') ? withoutApiRoot : `/${withoutApiRoot}`;

	return normalizedEndpoint.replace(/\/{2,}/g, '/');
}

export function parseJsonObject(value: unknown, label: string): JsonRecord {
	if (value === undefined || value === null || value === '') {
		return {};
	}

	if (typeof value === 'object' && !Array.isArray(value)) {
		return value as JsonRecord;
	}

	if (typeof value !== 'string') {
		throw new Error(`${label} must be a JSON object`);
	}

	const parsedValue = JSON.parse(value) as unknown;

	if (typeof parsedValue !== 'object' || parsedValue === null || Array.isArray(parsedValue)) {
		throw new Error(`${label} must be a JSON object`);
	}

	return parsedValue as JsonRecord;
}

export function cleanQueryParameters(value: JsonRecord): JsonRecord {
	const query: JsonRecord = {};

	for (const [key, entryValue] of Object.entries(value)) {
		if (entryValue !== undefined && entryValue !== null && entryValue !== '') {
			query[key] = entryValue;
		}
	}

	return query;
}

export function isJsonRecord(value: unknown): value is JsonRecord {
	return typeof value === 'object' && value !== null && !Array.isArray(value);
}
