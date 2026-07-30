"use strict";
var __createBinding = (this && this.__createBinding) || (Object.create ? (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    var desc = Object.getOwnPropertyDescriptor(m, k);
    if (!desc || ("get" in desc ? !m.__esModule : desc.writable || desc.configurable)) {
      desc = { enumerable: true, get: function() { return m[k]; } };
    }
    Object.defineProperty(o, k2, desc);
}) : (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    o[k2] = m[k];
}));
var __setModuleDefault = (this && this.__setModuleDefault) || (Object.create ? (function(o, v) {
    Object.defineProperty(o, "default", { enumerable: true, value: v });
}) : function(o, v) {
    o["default"] = v;
});
var __importStar = (this && this.__importStar) || function (mod) {
    if (mod && mod.__esModule) return mod;
    var result = {};
    if (mod != null) for (var k in mod) if (k !== "default" && Object.prototype.hasOwnProperty.call(mod, k)) __createBinding(result, mod, k);
    __setModuleDefault(result, mod);
    return result;
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.ExcelFormWriter = void 0;
const n8n_workflow_1 = require("n8n-workflow");
const ExcelJS = __importStar(require("exceljs"));
class ExcelFormWriter {
    constructor() {
        this.description = {
            displayName: 'Excel Form Writer',
            name: 'excelFormWriter',
            icon: 'fa:table',
            group: ['transform'],
            version: 1,
            description: 'Fills an Excel template received as binary data and outputs the result as binary data.',
            defaults: {
                name: 'Excel Form Writer',
            },
            inputs: ['main'],
            outputs: ['main'],
            properties: [
                {
                    displayName: 'Input Binary Field',
                    name: 'inputBinaryProperty',
                    type: 'string',
                    default: 'data',
                    required: true,
                    description: 'O nome do campo binário que contém o template do Excel.',
                },
                {
                    displayName: 'Output Binary Field',
                    name: 'outputBinaryProperty',
                    type: 'string',
                    default: 'data',
                    required: true,
                    description: 'O nome do campo binário onde o arquivo modificado será salvo.',
                },
                {
                    displayName: 'Cell Data (JSON)',
                    name: 'cellData',
                    type: 'string',
                    default: '[{"cell": "B7", "value": "Max Mustermann"}, {"cell": "E2", "value": 12345}]',
                    required: true,
                    typeOptions: {
                        multiline: true,
                    },
                    placeholder: '[\n  { \"cell\": \"B7\", \"value\": \"Max Mustermann\" },\n  { \"cell\": \"E2\", \"value\": 12345 }\n]',
                    description: 'A JSON array of objects, each with "cell" and "value" keys. Can be an expression.',
                },
            ],
        };
    }
    async execute() {
        const items = this.getInputData();
        const returnData = [];
        for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
            try {
                const inputBinaryProperty = this.getNodeParameter('inputBinaryProperty', itemIndex, 'data');
                const outputBinaryProperty = this.getNodeParameter('outputBinaryProperty', itemIndex, 'data');
                const cellDataJson = this.getNodeParameter('cellData', itemIndex, '[]');
                let cellData;
                try {
                    cellData = JSON.parse(cellDataJson);
                    if (!Array.isArray(cellData)) {
                        throw new Error('Cell Data must be a JSON array.');
                    }
                }
                catch (error) {
                    throw new n8n_workflow_1.NodeOperationError(this.getNode(), 'Cell Data is not valid JSON. Please provide a valid JSON array.', { itemIndex });
                }
                const buffer = await this.helpers.getBinaryDataBuffer(itemIndex, inputBinaryProperty);
                const workbook = new ExcelJS.Workbook();
                await workbook.xlsx.load(buffer);
                const worksheet = workbook.worksheets[0];
                if (!worksheet) {
                    throw new n8n_workflow_1.NodeOperationError(this.getNode(), 'No worksheets found in the template file.');
                }
                for (const entry of cellData) {
                    if (entry.cell && entry.value !== undefined && entry.value !== null) {
                        const cell = worksheet.getCell(entry.cell);
                        cell.value = entry.value;
                    }
                }
                const outputBuffer = await workbook.xlsx.writeBuffer();
                const binaryData = await this.helpers.prepareBinaryData(
                    Buffer.from(outputBuffer),
                    'documento_preenchido.xlsx',
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                );
                const item = items[itemIndex];
                returnData.push({
                    json: item.json,
                    binary: Object.assign({}, item.binary || {}, { [outputBinaryProperty]: binaryData }),
                    pairedItem: { item: itemIndex },
                });
            }
            catch (error) {
                if (this.continueOnFail()) {
                    returnData.push({ json: { error: error.message }, pairedItem: { item: itemIndex } });
                    continue;
                }
                throw error;
            }
        }
        return [returnData];
    }
}
exports.ExcelFormWriter = ExcelFormWriter;
