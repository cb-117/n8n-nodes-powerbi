import type {
	IAuthenticateGeneric,
	ICredentialDataDecryptedObject,
	ICredentialTestRequest,
	ICredentialType,
	IDataObject,
	IHttpRequestHelper,
	Icon,
	INodeProperties,
} from 'n8n-workflow';

import { normalizeAuthorityHost } from '../nodes/PowerBi/utils';

interface TokenResponse {
	access_token?: string;
	error?: string;
	error_description?: string;
}

export class PowerBiServicePrincipalApi implements ICredentialType {
	name = 'powerBiServicePrincipalApi';

	displayName = 'Power BI Service Principal API';

	icon: Icon = { light: 'file:powerbi.svg', dark: 'file:powerbi.dark.svg' };

	documentationUrl = 'https://github.com/cb-117/n8n-nodes-powerbi#power-bi-service-principal-setup';

	properties: INodeProperties[] = [
		{
			displayName: 'Tenant ID',
			name: 'tenantId',
			type: 'string',
			default: '',
			required: true,
			placeholder: '00000000-0000-0000-0000-000000000000',
			description: 'The Microsoft Entra tenant ID that owns the Power BI tenant',
		},
		{
			displayName: 'Client ID',
			name: 'clientId',
			type: 'string',
			default: '',
			required: true,
			description: 'The application client ID for the Entra app registration',
		},
		{
			displayName: 'Client Secret',
			name: 'clientSecret',
			type: 'string',
			typeOptions: {
				password: true,
			},
			default: '',
			required: true,
			description: 'A client secret for the Entra app registration',
		},
		{
			displayName: 'Authority Host',
			name: 'authorityHost',
			type: 'string',
			default: 'https://login.microsoftonline.com',
			required: true,
			description:
				'The Microsoft identity authority host. Use a national cloud host if your tenant is not in the public cloud.',
		},
		{
			displayName: 'Power BI API Base URL',
			name: 'apiBaseUrl',
			type: 'string',
			default: 'https://api.powerbi.com/v1.0/myorg',
			required: true,
			description:
				'The Power BI REST API base URL. Change this only for sovereign cloud tenants or private test environments.',
		},
		{
			displayName: 'OAuth Scope',
			name: 'scope',
			type: 'string',
			default: 'https://analysis.windows.net/powerbi/api/.default',
			required: true,
			description: 'The client credentials OAuth scope to request from Microsoft identity platform',
		},
	];

	preAuthentication = async function (
		this: IHttpRequestHelper,
		credentials: ICredentialDataDecryptedObject,
	): Promise<IDataObject> {
		const authorityHost = normalizeAuthorityHost(credentials.authorityHost);
		const tenantId = encodeURIComponent(String(credentials.tenantId).trim());
		const tokenUrl = `${authorityHost}/${tenantId}/oauth2/v2.0/token`;

		const body = new URLSearchParams({
			client_id: String(credentials.clientId),
			client_secret: String(credentials.clientSecret),
			grant_type: 'client_credentials',
			scope: String(credentials.scope),
		}).toString();

		const response = (await this.helpers.httpRequest({
			method: 'POST',
			url: tokenUrl,
			headers: {
				'Content-Type': 'application/x-www-form-urlencoded',
			},
			body,
			json: true,
		})) as TokenResponse;

		if (!response.access_token) {
			const message =
				response.error_description ??
				response.error ??
				'Microsoft identity platform did not return an access token';
			throw new Error(message);
		}

		return {
			accessToken: response.access_token,
		};
	};

	authenticate: IAuthenticateGeneric = {
		type: 'generic',
		properties: {
			headers: {
				Authorization: '=Bearer {{$credentials.accessToken}}',
			},
		},
	};

	test: ICredentialTestRequest = {
		request: {
			baseURL: '={{$credentials.apiBaseUrl}}',
			url: '/groups',
			qs: {
				$top: '1',
			},
		},
	};
}
