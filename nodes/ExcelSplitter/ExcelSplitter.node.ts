import type {
	IExecuteFunctions,
	INodeExecutionData,
	INodeType,
	INodeTypeDescription,
} from 'n8n-workflow';

import * as XLSX from 'xlsx';

export class ExcelSplitter implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'Excel Splitter',
		name: 'excelSplitter',
		icon: 'file:excel-splitter.svg',
		group: ['transform'],
		version: 1,
		subtitle: '={{$parameter["operation"]}}',
		description: 'Split Excel files into separate sheets or get sheet information',
		defaults: {
			name: 'Excel Splitter',
		},
		inputs: ['main'],
		outputs: ['main'],
		properties: [
			{
				displayName: 'Operation',
				name: 'operation',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Get Sheet Names',
						value: 'getSheetNames',
						description: 'Get list of all sheet names from an Excel file',
						action: 'Get sheet names from excel file',
					},
					{
						name: 'Split Sheets',
						value: 'splitSheets',
						description: 'Split Excel file into separate files (one per sheet)',
						action: 'Split excel file into separate sheets',
					},
					{
						name: 'Extract Sheet',
						value: 'extractSheet',
						description: 'Extract a specific sheet from an Excel file',
						action: 'Extract a specific sheet from excel file',
					},
				],
				default: 'getSheetNames',
			},
			{
				displayName: 'Binary Property',
				name: 'binaryProperty',
				type: 'string',
				default: 'data',
				required: true,
				description: 'Name of the binary property containing the Excel file',
			},
			{
				displayName: 'Sheet',
				name: 'sheetSelector',
				type: 'options',
				options: [
					{
						name: 'By Name',
						value: 'byName',
					},
					{
						name: 'By Index',
						value: 'byIndex',
					},
				],
				default: 'byName',
				displayOptions: {
					show: {
						operation: ['extractSheet'],
					},
				},
				description: 'How to select the sheet to extract',
			},
			{
				displayName: 'Sheet Name',
				name: 'sheetName',
				type: 'string',
				default: '',
				displayOptions: {
					show: {
						operation: ['extractSheet'],
						sheetSelector: ['byName'],
					},
				},
				description: 'Name of the sheet to extract',
			},
			{
				displayName: 'Sheet Index',
				name: 'sheetIndex',
				type: 'number',
				default: 1,
				typeOptions: {
					minValue: 1,
				},
				displayOptions: {
					show: {
						operation: ['extractSheet'],
						sheetSelector: ['byIndex'],
					},
				},
				description: 'Index of the sheet to extract (1-based)',
			},
			{
				displayName: 'Output Format',
				name: 'outputFormat',
				type: 'options',
				options: [
					{
						name: 'XLSX',
						value: 'xlsx',
					},
					{
						name: 'CSV',
						value: 'csv',
					},
					{
						name: 'JSON',
						value: 'json',
					},
				],
				default: 'xlsx',
				displayOptions: {
					show: {
						operation: ['splitSheets', 'extractSheet'],
					},
				},
				description: 'Output format for the extracted sheets',
			},
			{
				displayName: 'Options',
				name: 'options',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				displayOptions: {
					show: {
						operation: ['splitSheets', 'extractSheet'],
					},
				},
				options: [
					{
						displayName: 'Include Empty Sheets',
						name: 'includeEmpty',
						type: 'boolean',
						default: true,
						description: 'Whether to include sheets that have no data',
					},
					{
						displayName: 'File Name Prefix',
						name: 'fileNamePrefix',
						type: 'string',
						default: '',
						description: 'Prefix to add to output file names',
					},
				],
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		const returnData: INodeExecutionData[] = [];

		for (let i = 0; i < items.length; i++) {
			try {
				const operation = this.getNodeParameter('operation', i) as string;
				const binaryProperty = this.getNodeParameter('binaryProperty', i) as string;

				// Get binary data
				const binaryData = items[i].binary?.[binaryProperty];
				if (!binaryData) {
					throw new Error(`No binary data found in property "${binaryProperty}"`);
				}

				// Read the Excel file
				const buffer = await this.helpers.getBinaryDataBuffer(i, binaryProperty);
				const workbook = XLSX.read(buffer, { type: 'buffer' });
				const sheetNames = workbook.SheetNames;

				if (operation === 'getSheetNames') {
					// Return sheet names as JSON
					returnData.push({
						json: {
							fileName: binaryData.fileName || 'unknown',
							sheetCount: sheetNames.length,
							sheets: sheetNames,
							sheetList: sheetNames.map((name, index) => ({
								index: index + 1,
								name,
							})),
						},
						pairedItem: { item: i },
					});
				} else if (operation === 'splitSheets') {
					// Split into separate files
					const outputFormat = this.getNodeParameter('outputFormat', i) as string;
					const options = this.getNodeParameter('options', i) as {
						includeEmpty?: boolean;
						fileNamePrefix?: string;
					};
					const includeEmpty = options.includeEmpty !== false;
					const fileNamePrefix = options.fileNamePrefix || '';
					const originalFileName = binaryData.fileName?.replace(/\.[^/.]+$/, '') || 'sheet';

					for (let sheetIndex = 0; sheetIndex < sheetNames.length; sheetIndex++) {
						const sheetName = sheetNames[sheetIndex];
						const worksheet = workbook.Sheets[sheetName];

						// Check if sheet has data
						const range = XLSX.utils.decode_range(worksheet['!ref'] || 'A1');
						const hasData = range.e.r > 0 || range.e.c > 0 || worksheet['A1'];

						if (!hasData && !includeEmpty) {
							continue;
						}

						let outputData: Buffer;
						let mimeType: string;
						let extension: string;

						if (outputFormat === 'csv') {
							const csvContent = XLSX.utils.sheet_to_csv(worksheet);
							outputData = Buffer.from(csvContent, 'utf-8');
							mimeType = 'text/csv';
							extension = 'csv';
						} else if (outputFormat === 'json') {
							const jsonContent = XLSX.utils.sheet_to_json(worksheet);
							outputData = Buffer.from(JSON.stringify(jsonContent, null, 2), 'utf-8');
							mimeType = 'application/json';
							extension = 'json';
						} else {
							// XLSX - create new workbook with single sheet
							const newWorkbook = XLSX.utils.book_new();
							XLSX.utils.book_append_sheet(newWorkbook, worksheet, sheetName);
							outputData = Buffer.from(XLSX.write(newWorkbook, { type: 'buffer', bookType: 'xlsx' }));
							mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
							extension = 'xlsx';
						}

						const fileName = `${fileNamePrefix}${originalFileName}_${sheetName}.${extension}`;

						returnData.push({
							json: {
								sheetName,
								sheetIndex: sheetIndex + 1,
								originalFile: binaryData.fileName,
								outputFormat,
							},
							binary: {
								data: await this.helpers.prepareBinaryData(outputData, fileName, mimeType),
							},
							pairedItem: { item: i },
						});
					}
				} else if (operation === 'extractSheet') {
					// Extract a specific sheet
					const sheetSelector = this.getNodeParameter('sheetSelector', i) as string;
					const outputFormat = this.getNodeParameter('outputFormat', i) as string;
					const options = this.getNodeParameter('options', i) as {
						fileNamePrefix?: string;
					};
					const fileNamePrefix = options.fileNamePrefix || '';

					let sheetName: string;
					let sheetIndex: number;

					if (sheetSelector === 'byName') {
						sheetName = this.getNodeParameter('sheetName', i) as string;
						sheetIndex = sheetNames.indexOf(sheetName);
						if (sheetIndex === -1) {
							throw new Error(`Sheet "${sheetName}" not found. Available sheets: ${sheetNames.join(', ')}`);
						}
					} else {
						sheetIndex = (this.getNodeParameter('sheetIndex', i) as number) - 1;
						if (sheetIndex < 0 || sheetIndex >= sheetNames.length) {
							throw new Error(`Sheet index out of range. File has ${sheetNames.length} sheets.`);
						}
						sheetName = sheetNames[sheetIndex];
					}

					const worksheet = workbook.Sheets[sheetName];
					const originalFileName = binaryData.fileName?.replace(/\.[^/.]+$/, '') || 'sheet';

					let outputData: Buffer;
					let mimeType: string;
					let extension: string;

					if (outputFormat === 'csv') {
						const csvContent = XLSX.utils.sheet_to_csv(worksheet);
						outputData = Buffer.from(csvContent, 'utf-8');
						mimeType = 'text/csv';
						extension = 'csv';
					} else if (outputFormat === 'json') {
						const jsonContent = XLSX.utils.sheet_to_json(worksheet);
						outputData = Buffer.from(JSON.stringify(jsonContent, null, 2), 'utf-8');
						mimeType = 'application/json';
						extension = 'json';
					} else {
						// XLSX - create new workbook with single sheet
						const newWorkbook = XLSX.utils.book_new();
						XLSX.utils.book_append_sheet(newWorkbook, worksheet, sheetName);
						outputData = Buffer.from(XLSX.write(newWorkbook, { type: 'buffer', bookType: 'xlsx' }));
						mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
						extension = 'xlsx';
					}

					const fileName = `${fileNamePrefix}${originalFileName}_${sheetName}.${extension}`;

					returnData.push({
						json: {
							sheetName,
							sheetIndex: sheetIndex + 1,
							originalFile: binaryData.fileName,
							outputFormat,
						},
						binary: {
							data: await this.helpers.prepareBinaryData(outputData, fileName, mimeType),
						},
						pairedItem: { item: i },
					});
				}
			} catch (error) {
				if (this.continueOnFail()) {
					returnData.push({
						json: { error: (error as Error).message },
						pairedItem: { item: i },
					});
					continue;
				}
				throw error;
			}
		}

		return [returnData];
	}
}
