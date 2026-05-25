import type { IDataObject, IExecuteFunctions, IHttpRequestMethods, IHttpRequestOptions } from 'n8n-workflow';

import {
	cleanQueryParameters,
	isJsonRecord,
	normalizeBaseUrl,
	normalizePowerBiEndpoint,
	type JsonRecord,
} from './utils';

interface PowerBiCredentials {
	tenantId: string;
	clientId: string;
	clientSecret: string;
	authorityHost: string;
	apiBaseUrl: string;
	scope: string;
}

export interface PowerBiApiResponse {
	body: unknown;
	headers: IDataObject;
	statusCode?: number;
}

function getHeader(headers: IDataObject, name: string): string | undefined {
	const header = headers[name] ?? headers[name.toLowerCase()] ?? headers[name.toUpperCase()];

	if (typeof header === 'string') {
		return header;
	}

	if (Array.isArray(header) && typeof header[0] === 'string') {
		return header[0];
	}

	return undefined;
}

function normalizeHttpResponse(response: unknown): PowerBiApiResponse {
	if (isJsonRecord(response) && ('body' in response || 'headers' in response || 'statusCode' in response)) {
		return {
			body: response.body,
			headers: isJsonRecord(response.headers) ? (response.headers as IDataObject) : {},
			statusCode: typeof response.statusCode === 'number' ? response.statusCode : undefined,
		};
	}

	return {
		body: response,
		headers: {},
	};
}

export function summarizePowerBiResponse(response: PowerBiApiResponse): IDataObject[] {
	const requestId =
		getHeader(response.headers, 'x-ms-request-id') ??
		getHeader(response.headers, 'requestId') ??
		getHeader(response.headers, 'request-id');
	const location = getHeader(response.headers, 'location');

	if (isJsonRecord(response.body) && Array.isArray(response.body.value)) {
		return response.body.value.map((item) => {
			if (isJsonRecord(item)) {
				return item as IDataObject;
			}

			return { value: item };
		});
	}

	if (Array.isArray(response.body)) {
		return response.body.map((item) => {
			if (isJsonRecord(item)) {
				return item as IDataObject;
			}

			return { value: item };
		});
	}

	if (isJsonRecord(response.body) && Object.keys(response.body).length > 0) {
		return [response.body as IDataObject];
	}

	return [
		{
			success: true,
			statusCode: response.statusCode,
			requestId,
			location,
		},
	];
}

export async function powerBiApiRequest(
	this: IExecuteFunctions,
	method: IHttpRequestMethods,
	endpoint: string,
	body: JsonRecord = {},
	query: JsonRecord = {},
): Promise<PowerBiApiResponse> {
	const credentials = (await this.getCredentials('powerBiServicePrincipalApi')) as unknown as PowerBiCredentials;
	const baseUrl = normalizeBaseUrl(credentials.apiBaseUrl);
	const normalizedEndpoint = normalizePowerBiEndpoint(endpoint, baseUrl);
	const requestBody = Object.keys(body).length > 0 ? body : undefined;
	const queryParameters = cleanQueryParameters(query);

	const options: IHttpRequestOptions = {
		method,
		url: `${baseUrl}${normalizedEndpoint}`,
		headers: {
			Accept: 'application/json',
		},
		qs: queryParameters as IDataObject,
		json: true,
		returnFullResponse: true,
	};

	if (requestBody !== undefined) {
		options.body = requestBody;
		options.headers = {
			...options.headers,
			'Content-Type': 'application/json',
		};
	}

	const response = await this.helpers.httpRequestWithAuthentication.call(
		this,
		'powerBiServicePrincipalApi',
		options,
	);

	return normalizeHttpResponse(response);
}
