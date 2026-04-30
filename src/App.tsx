/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  Upload, 
  FileDown, 
  FileSpreadsheet, 
  Download, 
  AlertCircle, 
  CheckCircle2, 
  FileCode,
  ArrowRight
} from 'lucide-react';

export default function App() {
  const [data, setData] = useState<any[]>([]);
  const [columns, setColumns] = useState<string[]>([]);
  const [fileName, setFileName] = useState<string>('');
  const [xmlOutput, setXmlOutput] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        
        // Ensure dates are parsed properly or read as text if needed
        const json = XLSX.utils.sheet_to_json(ws, { raw: false, dateNF: 'yyyy-mm-dd' });
        
        if (json.length > 0) {
          const cols = Object.keys(json[0] as object);
          setColumns(cols);
          setData(json);
          generateXML(json);
        } else {
          setData([]);
          setColumns([]);
          setXmlOutput('');
          alert('The uploaded Excel file is empty.');
        }
      } catch (error) {
        console.error("Error parsing the Excel file", error);
        alert('Error parsing the Excel file. Please ensure it is a valid Excel document.');
      }
    };
    reader.readAsBinaryString(file);
    
    // Reset file input so the same file can be selected again
    if (fileInputRef.current) {
        fileInputRef.current.value = '';
    }
  };

  const escapeXml = (unsafe: any) => {
    if (unsafe == null) return '';
    return String(unsafe).replace(/[<>&'"]/g, (c) => {
        switch (c) {
            case '<': return '&lt;';
            case '>': return '&gt;';
            case '&': return '&amp;';
            case '\'': return '&apos;';
            case '"': return '&quot;';
            default: return c;
        }
    });
  };

  const generateXML = (jsonData: any[]) => {
    // Generate an ISO 20022 / FpML style XML structure for HKTR Report
    // This is a boilerplate structure and should be customized based on exact HKMA schema.
    
    let xml = `<?xml version="1.0" encoding="UTF-8"?>\n`;
    xml += `<Document xmlns="urn:iso:std:iso:20022:tech:xsd:auth.030.001.01">\n`;
    xml += `  <DerivsTradRpt>\n`;
    
    jsonData.forEach((row, index) => {
      xml += `    <TradData>\n`;
      xml += `      <RptgNtty>\n`;
      xml += `        <Id>${escapeXml(row['ReportingEntity'] || '')}</Id>\n`;
      xml += `      </RptgNtty>\n`;
      xml += `      <TradId>\n`;
      xml += `        <UnqTxIdr>${escapeXml(row['TradeId'] || '')}</UnqTxIdr>\n`;
      xml += `      </TradId>\n`;
      xml += `      <CtrPty>\n`;
      xml += `        <Id>${escapeXml(row['CounterpartyId'] || '')}</Id>\n`;
      xml += `      </CtrPty>\n`;
      xml += `      <TradAttrs>\n`;
      xml += `        <TradDt>${escapeXml(row['TradeDate'] || '')}</TradDt>\n`;
      xml += `        <FctvDt>${escapeXml(row['EffectiveDate'] || '')}</FctvDt>\n`;
      xml += `        <MtrtyDt>${escapeXml(row['MaturityDate'] || '')}</MtrtyDt>\n`;
      xml += `        <NotnlAmt Ccy="${escapeXml(row['Currency'] || '')}">${escapeXml(row['NotionalAmount'] || '')}</NotnlAmt>\n`;
      xml += `        <AsstCls>${escapeXml(row['AssetClass'] || '')}</AsstCls>\n`;
      xml += `        <PdctTyp>${escapeXml(row['ProductType'] || '')}</PdctTyp>\n`;
      xml += `      </TradAttrs>\n`;
      xml += `    </TradData>\n`;
    });
    
    xml += `  </DerivsTradRpt>\n`;
    xml += `</Document>`;
    
    setXmlOutput(xml);
  };

  const downloadExcelTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([{
      ReportingEntity: 'LEI12345678901234567',
      TradeId: 'TRADE-2023-001',
      CounterpartyId: 'LEI98765432109876543',
      TradeDate: '2023-10-01',
      EffectiveDate: '2023-10-03',
      MaturityDate: '2024-10-03',
      Currency: 'HKD',
      NotionalAmount: 1000000,
      AssetClass: 'InterestRate',
      ProductType: 'Swap'
    }]);
    
    // Auto-size columns slightly
    ws['!cols'] = [
      { wch: 25 }, { wch: 20 }, { wch: 25 }, { wch: 15 }, 
      { wch: 15 }, { wch: 15 }, { wch: 10 }, { wch: 20 }, 
      { wch: 15 }, { wch: 15 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Trades");
    XLSX.writeFile(wb, "HKTR_Reporting_Template.xlsx");
  };

  const downloadXML = () => {
    if (!xmlOutput) return;
    const blob = new Blob([xmlOutput], { type: 'text/xml' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `HKTR_Report_${new Date().toISOString().slice(0,10)}.xml`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-gray-50 text-gray-900 font-sans">
      <header className="bg-white border-b border-gray-200">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="bg-blue-600 p-2 rounded-lg">
              <FileCode className="h-5 w-5 text-white" />
            </div>
            <h1 className="text-xl font-bold tracking-tight text-gray-900">
              HKTR Reporter Utility
            </h1>
          </div>
          <a href="https://hktr.hkma.gov.hk" target="_blank" rel="noopener noreferrer" className="text-sm font-medium text-blue-600 hover:text-blue-800">
            HKMA HKTR Official Site &rarr;
          </a>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8 space-y-8">
        <section className="bg-white shadow-sm ring-1 ring-gray-900/5 sm:rounded-xl md:col-span-2 p-6">
          <div className="flex flex-col md:flex-row gap-8 items-start">
            
            {/* Left Column: Instructions & Actions */}
            <div className="flex-1 space-y-6">
              <div>
                <h2 className="text-base font-semibold leading-7 text-gray-900">
                  Generate XML from Excel
                </h2>
                <p className="mt-1 text-sm leading-6 text-gray-500">
                  To report derivative trades via HKTR, data must be formatted correctly. Use this tool to upload your completed Excel template and generate the target XML.
                </p>
              </div>

              <div className="space-y-4">
                <div className="flex items-start gap-4 p-4 rounded-lg border border-gray-200 bg-gray-50">
                  <div className="mt-1 bg-white p-1 rounded-md shadow-sm border border-gray-200">
                    <FileSpreadsheet className="w-5 h-5 text-green-600" />
                  </div>
                  <div>
                    <h3 className="text-sm font-medium text-gray-900">Step 1: Get the template</h3>
                    <p className="text-sm text-gray-500 mt-1">
                      Download the standard Excel template to ensure your columns map correctly to the XML schema.
                    </p>
                    <button
                      onClick={downloadExcelTemplate}
                      className="mt-3 inline-flex items-center gap-2 px-3 py-1.5 text-sm font-medium text-green-700 bg-green-50 hover:bg-green-100 border border-green-200 rounded-md transition-colors"
                    >
                      <FileDown className="w-4 h-4" />
                      Download Template
                    </button>
                  </div>
                </div>

                <div className="flex flex-col gap-2 p-4 rounded-lg border border-gray-200 bg-white shadow-sm">
                  <h3 className="text-sm font-medium text-gray-900">Step 2: Upload completed Excel</h3>
                  
                  <div className="mt-2 flex justify-center rounded-lg border border-dashed border-gray-900/25 px-6 py-10">
                    <div className="text-center">
                      <Upload className="mx-auto h-12 w-12 text-gray-300" aria-hidden="true" />
                      <div className="mt-4 flex text-sm leading-6 text-gray-600 justify-center">
                        <label
                          htmlFor="file-upload"
                          className="relative cursor-pointer rounded-md bg-white font-semibold text-blue-600 focus-within:outline-none focus-within:ring-2 focus-within:ring-blue-600 focus-within:ring-offset-2 hover:text-blue-500"
                        >
                          <span>Upload a file</span>
                          <input 
                            id="file-upload" 
                            name="file-upload" 
                            type="file" 
                            accept=".xlsx, .xls"
                            className="sr-only" 
                            ref={fileInputRef}
                            onChange={handleFileUpload}
                          />
                        </label>
                        <p className="pl-1">or drag and drop</p>
                      </div>
                      <p className="text-xs leading-5 text-gray-500">XLSX, XLS up to 10MB</p>
                    </div>
                  </div>
                </div>
              </div>
            </div>

            {/* Right Column: Status & Output */}
            <div className="flex-1 w-full bg-gray-50 rounded-xl border border-gray-200 p-6 flex flex-col min-h-[400px]">
              <h3 className="text-sm font-semibold text-gray-900 flex items-center gap-2 mb-4">
                Conversion Status
                {data.length > 0 && <span className="inline-flex items-center rounded-full bg-green-50 px-2 py-1 text-xs font-medium text-green-700 ring-1 ring-inset ring-green-600/20">{data.length} records processed</span>}
              </h3>
              
              {!fileName ? (
                <div className="flex-1 flex flex-col items-center justify-center text-center">
                  <FileCode className="w-12 h-12 text-gray-300 mb-3" />
                  <p className="text-sm text-gray-500 max-w-[250px]">
                    Upload an Excel file to see the parsed attributes and generated XML.
                  </p>
                </div>
              ) : (
                <div className="flex-1 flex flex-col space-y-4">
                  <div className="flex items-center gap-3 bg-white p-3 rounded-md border border-gray-200 shadow-sm">
                    <CheckCircle2 className="w-5 h-5 text-green-500 shrink-0" />
                    <div className="min-w-0">
                      <p className="text-sm font-medium text-gray-900 truncate" title={fileName}>{fileName}</p>
                      <p className="text-xs text-gray-500">Successfully parsed</p>
                    </div>
                  </div>
                  
                  <div className="flex-1 bg-white border border-gray-200 rounded-md overflow-hidden flex flex-col">
                    <div className="bg-gray-100 px-3 py-2 border-b border-gray-200 flex justify-between items-center">
                      <span className="text-xs font-medium text-gray-700 uppercase tracking-wider">Generated XML Preview</span>
                    </div>
                    <div className="flex-1 p-3 overflow-auto text-xs font-mono text-gray-800 bg-gray-50 whitespace-pre max-h-[300px]">
                      {xmlOutput.substring(0, 1500)}
                      {xmlOutput.length > 1500 && '\n\n... (truncated for preview)'}
                    </div>
                  </div>

                  <button
                    onClick={downloadXML}
                    disabled={!xmlOutput}
                    className="w-full flex justify-center items-center gap-2 rounded-md bg-blue-600 px-3 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-blue-500 focus-visible:outline focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600 disabled:opacity-50 disabled:cursor-not-allowed transition-colors"
                  >
                    <Download className="w-4 h-4" />
                    Download XML file
                  </button>
                </div>
              )}
            </div>
          </div>
        </section>

        {data.length > 0 && (
          <section className="bg-white shadow-sm ring-1 ring-gray-900/5 sm:rounded-xl p-6">
            <h2 className="text-base font-semibold leading-7 text-gray-900 mb-4">
              Parsed Data Preview
            </h2>
            <div className="overflow-x-auto ring-1 ring-gray-300 rounded-lg">
              <table className="min-w-full divide-y divide-gray-300">
                <thead className="bg-gray-50">
                  <tr>
                    {columns.map((col, i) => (
                      <th key={i} scope="col" className="px-3 py-3.5 text-left text-sm font-semibold text-gray-900 whitespace-nowrap">
                        {col}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-200 bg-white">
                  {data.slice(0, 10).map((row, i) => (
                    <tr key={i} className="hover:bg-gray-50">
                      {columns.map((col, j) => (
                        <td key={j} className="whitespace-nowrap px-3 py-3 text-sm text-gray-500">
                          {row[col] !== undefined ? String(row[col]) : ''}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {data.length > 10 && (
              <p className="mt-3 text-sm text-gray-500 italic">Showing first 10 rows of {data.length} total rows.</p>
            )}
          </section>
        )}

      </main>
    </div>
  );
}
