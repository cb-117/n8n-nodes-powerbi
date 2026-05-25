import assert from 'node:assert/strict';
import test from 'node:test';

import {
	buildDatasetPath,
	buildWorkspacePath,
	cleanQueryParameters,
	normalizeBaseUrl,
	normalizePowerBiEndpoint,
	parseJsonObject,
} from '../dist/nodes/PowerBi/utils.js';

test('builds encoded workspace and dataset paths', () => {
	assert.equal(buildWorkspacePath(' workspace id '), '/groups/workspace%20id');
	assert.equal(buildDatasetPath('workspace/id', 'dataset id', '/refreshes'), '/groups/workspace%2Fid/datasets/dataset%20id/refreshes');
});

test('normalizes Power BI API base URL and endpoint variants', () => {
	assert.equal(normalizeBaseUrl('https://api.powerbi.com/v1.0/myorg///'), 'https://api.powerbi.com/v1.0/myorg');
	assert.equal(normalizePowerBiEndpoint('groups'), '/groups');
	assert.equal(
		normalizePowerBiEndpoint('https://api.powerbi.com/v1.0/myorg/groups'),
		'/groups',
	);
});

test('parses JSON object parameters and rejects non-object payloads', () => {
	assert.deepEqual(parseJsonObject('{"$top": 5}', 'Query Parameters'), { $top: 5 });
	assert.deepEqual(parseJsonObject('', 'Request Body'), {});
	assert.throws(() => parseJsonObject('[1, 2]', 'Request Body'), /Request Body must be a JSON object/);
});

test('removes empty query parameter values', () => {
	assert.deepEqual(cleanQueryParameters({ $top: 50, empty: '', missing: null, keep: false }), {
		$top: 50,
		keep: false,
	});
});
