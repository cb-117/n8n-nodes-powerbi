import {
	type IDataObject,
	type IExecuteFunctions,
	type INodeExecutionData,
	type INodeProperties,
	type INodeType,
	type INodeTypeDescription,
	NodeConnectionTypes,
	NodeOperationError,
} from 'n8n-workflow';

import { powerBiApiRequest, summarizePowerBiResponse } from './helpers';
import { buildDatasetPath, buildWorkspacePath, parseJsonObject, type JsonRecord } from './utils';

const resourceOptions: INodeProperties = {
	displayName: 'Resource',
	name: 'resource',
	type: 'options',
	noDataExpression: true,
	options: [
		{
			name: 'API Request',
			value: 'apiRequest',
		},
		{
			name: 'Dataset',
			value: 'dataset',
		},
		{
			name: 'Report',
			value: 'report',
		},
		{
			name: 'Workspace',
			value: 'workspace',
		},
	],
	default: 'workspace',
};

const operationOptions: INodeProperties[] = [
	{
		displayName: 'Operation',
		name: 'operation',
		type: 'options',
		noDataExpression: true,
		displayOptions: {
			show: {
				resource: ['workspace'],
			},
		},
		options: [
			{
				name: 'Get',
				value: 'get',
				action: 'Get a workspace',
			},
			{
				name: 'Get Many',
				value: 'getMany',
				action: 'Get many workspaces',
			},
		],
		default: 'getMany',
	},
	{
		displayName: 'Operation',
		name: 'operation',
		type: 'options',
		noDataExpression: true,
		displayOptions: {
			show: {
				resource: ['dataset'],
			},
		},
		options: [
			{
				name: 'Get',
				value: 'get',
				action: 'Get a dataset',
			},
			{
				name: 'Get Many',
				value: 'getMany',
				action: 'Get many datasets',
			},
			{
				name: 'Get Refresh History',
				value: 'getRefreshHistory',
				action: 'Get dataset refresh history',
			},
			{
				name: 'Refresh',
				value: 'refresh',
				action: 'Refresh a dataset',
			},
		],
		default: 'getMany',
	},
	{
		displayName: 'Operation',
		name: 'operation',
		type: 'options',
		noDataExpression: true,
		displayOptions: {
			show: {
				resource: ['report'],
			},
		},
		options: [
			{
				name: 'Get',
				value: 'get',
				action: 'Get a report',
			},
			{
				name: 'Get Many',
				value: 'getMany',
				action: 'Get many reports',
			},
		],
		default: 'getMany',
	},
	{
		displayName: 'Operation',
		name: 'operation',
		type: 'options',
		noDataExpression: true,
		displayOptions: {
			show: {
				resource: ['apiRequest'],
			},
		},
		options: [
			{
				name: 'Request',
				value: 'request',
				action: 'Make an authenticated request',
			},
		],
		default: 'request',
	},
];

const workspaceIdProperty: INodeProperties = {
	displayName: 'Workspace ID',
	name: 'workspaceId',
	type: 'string',
	default: '',
	required: true,
	displayOptions: {
		show: {
			resource: ['workspace', 'dataset', 'report'],
			operation: ['get', 'getMany', 'getRefreshHistory', 'refresh'],
		},
	},
	description: 'The Power BI workspace ID, also called groupId in the REST API',
};

const datasetIdProperty: INodeProperties = {
	displayName: 'Dataset ID',
	name: 'datasetId',
	type: 'string',
	default: '',
	required: true,
	displayOptions: {
		show: {
			resource: ['dataset'],
			operation: ['get', 'getRefreshHistory', 'refresh'],
		},
	},
	description: 'The Power BI semantic model ID, also called datasetId in the REST API',
};

const reportIdProperty: INodeProperties = {
	displayName: 'Report ID',
	name: 'reportId',
	type: 'string',
	default: '',
	required: true,
	displayOptions: {
		show: {
			resource: ['report'],
			operation: ['get'],
		},
	},
	description: 'The Power BI report ID',
};

const limitProperty: INodeProperties = {
	displayName: 'Limit',
	name: 'limit',
	type: 'number',
	typeOptions: {
		minValue: 1,
		maxValue: 5000,
	},
	default: 50,
	displayOptions: {
		show: {
			operation: ['getMany', 'getRefreshHistory'],
		},
	},
	description: 'Max number of results to return',
};

const refreshBodyProperty: INodeProperties = {
	displayName: 'Refresh Request Body',
	name: 'refreshRequestBody',
	type: 'json',
	default: '{}',
	displayOptions: {
		show: {
			resource: ['dataset'],
			operation: ['refresh'],
		},
	},
	description:
		'Optional Power BI refresh request payload. Leave empty for the common service-principal refresh request.',
};

const apiRequestProperties: INodeProperties[] = [
	{
		displayName: 'Method',
		name: 'method',
		type: 'options',
		options: [
			{
				name: 'DELETE',
				value: 'DELETE',
			},
			{
				name: 'GET',
				value: 'GET',
			},
			{
				name: 'PATCH',
				value: 'PATCH',
			},
			{
				name: 'POST',
				value: 'POST',
			},
			{
				name: 'PUT',
				value: 'PUT',
			},
		],
		default: 'GET',
		displayOptions: {
			show: {
				resource: ['apiRequest'],
			},
		},
	},
	{
		displayName: 'Endpoint',
		name: 'endpoint',
		type: 'string',
		default: '/groups',
		required: true,
		displayOptions: {
			show: {
				resource: ['apiRequest'],
			},
		},
		description:
			'Power BI REST API endpoint path, such as /groups. Full Power BI API URLs are accepted and normalized.',
	},
	{
		displayName: 'Query Parameters',
		name: 'queryParameters',
		type: 'json',
		default: '{}',
		displayOptions: {
			show: {
				resource: ['apiRequest'],
			},
		},
		description: 'Optional JSON object of query parameters',
	},
	{
		displayName: 'Request Body',
		name: 'requestBody',
		type: 'json',
		default: '{}',
		displayOptions: {
			show: {
				resource: ['apiRequest'],
			},
		},
		description: 'Optional JSON object request body',
	},
];

function getNumberParameter(executeFunctions: IExecuteFunctions, name: string, itemIndex: number): number {
	return executeFunctions.getNodeParameter(name, itemIndex) as number;
}

function getStringParameter(executeFunctions: IExecuteFunctions, name: string, itemIndex: number): string {
	return executeFunctions.getNodeParameter(name, itemIndex) as string;
}

function toExecutionData(
	executeFunctions: IExecuteFunctions,
	responseData: IDataObject[],
	itemIndex: number,
): INodeExecutionData[] {
	return executeFunctions.helpers.constructExecutionMetaData(executeFunctions.helpers.returnJsonArray(responseData), {
		itemData: {
			item: itemIndex,
		},
	});
}

async function executeOperation(
	executeFunctions: IExecuteFunctions,
	resource: string,
	operation: string,
	itemIndex: number,
) {
	if (resource === 'workspace') {
		return await executeWorkspaceOperation(executeFunctions, operation, itemIndex);
	}

	if (resource === 'dataset') {
		return await executeDatasetOperation(executeFunctions, operation, itemIndex);
	}

	if (resource === 'report') {
		return await executeReportOperation(executeFunctions, operation, itemIndex);
	}

	if (resource === 'apiRequest') {
		return await executeApiRequestOperation(executeFunctions, itemIndex);
	}

	throw new NodeOperationError(executeFunctions.getNode(), `Unsupported Power BI resource: ${resource}`);
}

async function executeWorkspaceOperation(
	executeFunctions: IExecuteFunctions,
	operation: string,
	itemIndex: number,
) {
	if (operation === 'getMany') {
		const limit = getNumberParameter(executeFunctions, 'limit', itemIndex);

		return await powerBiApiRequest.call(executeFunctions, 'GET', '/groups', {}, { $top: limit });
	}

	if (operation === 'get') {
		const workspaceId = getStringParameter(executeFunctions, 'workspaceId', itemIndex);

		return await powerBiApiRequest.call(executeFunctions, 'GET', buildWorkspacePath(workspaceId));
	}

	throw new NodeOperationError(executeFunctions.getNode(), `Unsupported workspace operation: ${operation}`);
}

async function executeDatasetOperation(
	executeFunctions: IExecuteFunctions,
	operation: string,
	itemIndex: number,
) {
	const workspaceId = getStringParameter(executeFunctions, 'workspaceId', itemIndex);

	if (operation === 'getMany') {
		return await powerBiApiRequest.call(executeFunctions, 'GET', buildWorkspacePath(workspaceId, '/datasets'));
	}

	const datasetId = getStringParameter(executeFunctions, 'datasetId', itemIndex);

	if (operation === 'get') {
		return await powerBiApiRequest.call(executeFunctions, 'GET', buildDatasetPath(workspaceId, datasetId));
	}

	if (operation === 'getRefreshHistory') {
		const limit = getNumberParameter(executeFunctions, 'limit', itemIndex);

		return await powerBiApiRequest.call(executeFunctions, 'GET', buildDatasetPath(workspaceId, datasetId, '/refreshes'), {}, {
			$top: limit,
		});
	}

	if (operation === 'refresh') {
		const requestBody = parseJsonObject(
			executeFunctions.getNodeParameter('refreshRequestBody', itemIndex),
			'Refresh Request Body',
		);

		return await powerBiApiRequest.call(
			executeFunctions,
			'POST',
			buildDatasetPath(workspaceId, datasetId, '/refreshes'),
			requestBody,
		);
	}

	throw new NodeOperationError(executeFunctions.getNode(), `Unsupported dataset operation: ${operation}`);
}

async function executeReportOperation(
	executeFunctions: IExecuteFunctions,
	operation: string,
	itemIndex: number,
) {
	const workspaceId = getStringParameter(executeFunctions, 'workspaceId', itemIndex);

	if (operation === 'getMany') {
		return await powerBiApiRequest.call(executeFunctions, 'GET', buildWorkspacePath(workspaceId, '/reports'));
	}

	if (operation === 'get') {
		const reportId = getStringParameter(executeFunctions, 'reportId', itemIndex);

		return await powerBiApiRequest.call(
			executeFunctions,
			'GET',
			buildWorkspacePath(workspaceId, `/reports/${encodeURIComponent(reportId.trim())}`),
		);
	}

	throw new NodeOperationError(executeFunctions.getNode(), `Unsupported report operation: ${operation}`);
}

async function executeApiRequestOperation(executeFunctions: IExecuteFunctions, itemIndex: number) {
	const method = getStringParameter(executeFunctions, 'method', itemIndex);
	const endpoint = getStringParameter(executeFunctions, 'endpoint', itemIndex);
	const queryParameters = parseJsonObject(
		executeFunctions.getNodeParameter('queryParameters', itemIndex),
		'Query Parameters',
	);
	const requestBody = parseJsonObject(executeFunctions.getNodeParameter('requestBody', itemIndex), 'Request Body');

	return await powerBiApiRequest.call(
		executeFunctions,
		method as 'DELETE' | 'GET' | 'PATCH' | 'POST' | 'PUT',
		endpoint,
		requestBody as JsonRecord,
		queryParameters as JsonRecord,
	);
}

export class PowerBi implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'Power BI',
		name: 'powerBi',
		icon: 'file:powerbi.svg',
		group: ['transform'],
		version: 1,
		subtitle: '={{$parameter["resource"] + ": " + $parameter["operation"]}}',
		description: 'Automate Microsoft Power BI workspace, semantic model, report, and refresh operations',
		defaults: {
			name: 'Power BI',
		},
		usableAsTool: true,
		inputs: [NodeConnectionTypes.Main],
		outputs: [NodeConnectionTypes.Main],
		credentials: [
			{
				name: 'powerBiServicePrincipalApi',
				required: true,
			},
		],
		properties: [
			resourceOptions,
			...operationOptions,
			workspaceIdProperty,
			datasetIdProperty,
			reportIdProperty,
			limitProperty,
			refreshBodyProperty,
			...apiRequestProperties,
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		const returnData: INodeExecutionData[] = [];

		for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
			try {
				const resource = getStringParameter(this, 'resource', itemIndex);
				const operation = getStringParameter(this, 'operation', itemIndex);
				const response = await executeOperation(this, resource, operation, itemIndex);
				const responseData = summarizePowerBiResponse(response);

				returnData.push(...toExecutionData(this, responseData, itemIndex));
			} catch (error) {
				if (this.continueOnFail()) {
					const errorMessage = error instanceof Error ? error.message : 'Unknown error';
					returnData.push({
						json: {
							error: errorMessage,
						},
						pairedItem: {
							item: itemIndex,
						},
					});
					continue;
				}

				throw new NodeOperationError(this.getNode(), error as Error, {
					itemIndex,
				});
			}
		}

		return [returnData];
	}
}
