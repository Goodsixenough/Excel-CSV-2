import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { Upload, FileSpreadsheet, ArrowRight, Download, AlertCircle } from 'lucide-react';

export default function App() {
  const [file1, setFile1] = useState<File | null>(null);
  const [file2, setFile2] = useState<File | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<boolean>(false);

  const [isDragging1, setIsDragging1] = useState(false);
  const [isDragging2, setIsDragging2] = useState(false);

  const file1InputRef = useRef<HTMLInputElement>(null);
  const file2InputRef = useRef<HTMLInputElement>(null);

  const handleFile1Change = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      setFile1(e.target.files[0]);
      setError(null);
      setSuccess(false);
    }
  };

  const handleFile2Change = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      setFile2(e.target.files[0]);
      setError(null);
      setSuccess(false);
    }
  };

  const handleDragOver1 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging1(true);
  };

  const handleDragLeave1 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging1(false);
  };

  const handleDrop1 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging1(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      setFile1(e.dataTransfer.files[0]);
      setError(null);
      setSuccess(false);
    }
  };

  const handleDragOver2 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging2(true);
  };

  const handleDragLeave2 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging2(false);
  };

  const handleDrop2 = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging2(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      setFile2(e.dataTransfer.files[0]);
      setError(null);
      setSuccess(false);
    }
  };

  const processFiles = async () => {
    if (!file1 || !file2) {
      setError('请先上传两个文件。');
      return;
    }

    setIsProcessing(true);
    setError(null);
    setSuccess(false);

    try {
      // Read File 1
      const data1 = await file1.arrayBuffer();
      const workbook1 = XLSX.read(data1, { type: 'array' });
      const sheetName1 = workbook1.SheetNames[0];
      const sheet1 = workbook1.Sheets[sheetName1];
      const aoa1 = XLSX.utils.sheet_to_json<any[]>(sheet1, { header: 1, defval: '' });

      // Read File 2
      const data2 = await file2.arrayBuffer();
      const workbook2 = XLSX.read(data2, { type: 'array' });
      const sheetName2 = workbook2.SheetNames[0];
      const sheet2 = workbook2.Sheets[sheetName2];
      const aoa2 = XLSX.utils.sheet_to_json<any[]>(sheet2, { header: 1, defval: '' });

      // Columns to extract from File 1 (0-indexed): E=4, I=8, O=14, Q=16, S=18
      const colsToExtract = [4, 8, 14, 16, 18];
      
      // Insert into File 2 after column G (index 6), so insert at index 7
      const insertIndex = 7;

      const maxRows = Math.max(aoa1.length, aoa2.length);
      const mergedAoa: any[][] = [];

      for (let i = 0; i < maxRows; i++) {
        const row1 = aoa1[i] || [];
        // Ensure row2 has at least enough elements up to insertIndex if it's a new row
        const row2 = aoa2[i] ? [...aoa2[i]] : new Array(insertIndex).fill('');

        // Pad row2 if it's shorter than the insert index
        while (row2.length < insertIndex) {
          row2.push('');
        }

        // Extract columns from row1
        const extractedCols = colsToExtract.map(colIdx => row1[colIdx] !== undefined ? row1[colIdx] : '');

        // Insert extracted columns into row2 at insertIndex
        row2.splice(insertIndex, 0, ...extractedCols);

        mergedAoa.push(row2);
      }

      // Create new workbook and sheet
      const newSheet = XLSX.utils.aoa_to_sheet(mergedAoa);
      const newWorkbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(newWorkbook, newSheet, sheetName2 || 'MergedData');

      // Generate file name
      const originalName = file2.name;
      const dotIndex = originalName.lastIndexOf('.');
      const namePart = dotIndex !== -1 ? originalName.substring(0, dotIndex) : originalName;
      const extPart = dotIndex !== -1 ? originalName.substring(dotIndex) : '.xlsx';
      const newFileName = `${namePart}_merged${extPart}`;

      // Write and download
      XLSX.writeFile(newWorkbook, newFileName);
      setSuccess(true);
    } catch (err: any) {
      console.error(err);
      setError(`处理文件时出错: ${err.message || '未知错误'}`);
    } finally {
      setIsProcessing(false);
    }
  };

  return (
    <div className="min-h-screen bg-gray-50 flex flex-col items-center py-12 px-4 sm:px-6 lg:px-8">
      <div className="max-w-3xl w-full space-y-8 bg-white p-10 rounded-2xl shadow-xl">
        <div className="text-center">
          <h2 className="text-3xl font-extrabold text-gray-900 tracking-tight">
            Excel/CSV 数据融合工具
          </h2>
          <p className="mt-4 text-lg text-gray-500">
            提取文件一的特定列（E, I, O, Q, S），并插入到文件二的第 G 列之后，原数据顺次后移。
          </p>
        </div>

        <div className="mt-10 space-y-8">
          {/* File 1 Upload */}
          <div 
            className={`p-6 rounded-xl border-2 border-dashed transition-colors ${
              isDragging1 ? 'bg-blue-100 border-blue-500' : 'bg-blue-50 border-blue-200 hover:border-blue-400'
            }`}
            onDragOver={handleDragOver1}
            onDragLeave={handleDragLeave1}
            onDrop={handleDrop1}
          >
            <div className="flex items-center justify-between">
              <div className="flex items-center space-x-4">
                <div className="bg-blue-100 p-3 rounded-full text-blue-600">
                  <FileSpreadsheet size={24} />
                </div>
                <div>
                  <h3 className="text-lg font-medium text-gray-900">文件一（数据源）</h3>
                  <p className="text-sm text-gray-500">将提取此文件的 E, I, O, Q, S 列。支持点击或拖拽上传</p>
                </div>
              </div>
              <div>
                <input
                  type="file"
                  accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel"
                  className="hidden"
                  ref={file1InputRef}
                  onChange={handleFile1Change}
                />
                <button
                  onClick={() => file1InputRef.current?.click()}
                  className="inline-flex items-center px-4 py-2 border border-transparent text-sm font-medium rounded-md shadow-sm text-white bg-blue-600 hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500"
                >
                  <Upload className="mr-2 -ml-1 h-4 w-4" />
                  {file1 ? '重新选择' : '选择文件'}
                </button>
              </div>
            </div>
            {file1 && (
              <div className="mt-4 text-sm text-blue-700 flex items-center">
                <span className="font-medium mr-2">已选择:</span> {file1.name}
              </div>
            )}
          </div>

          <div className="flex justify-center text-gray-400">
            <ArrowRight size={32} className="transform rotate-90 sm:rotate-0" />
          </div>

          {/* File 2 Upload */}
          <div 
            className={`p-6 rounded-xl border-2 border-dashed transition-colors ${
              isDragging2 ? 'bg-green-100 border-green-500' : 'bg-green-50 border-green-200 hover:border-green-400'
            }`}
            onDragOver={handleDragOver2}
            onDragLeave={handleDragLeave2}
            onDrop={handleDrop2}
          >
            <div className="flex items-center justify-between">
              <div className="flex items-center space-x-4">
                <div className="bg-green-100 p-3 rounded-full text-green-600">
                  <FileSpreadsheet size={24} />
                </div>
                <div>
                  <h3 className="text-lg font-medium text-gray-900">文件二（目标文件）</h3>
                  <p className="text-sm text-gray-500">数据将插入到此文件的第 G 列之后。支持点击或拖拽上传</p>
                </div>
              </div>
              <div>
                <input
                  type="file"
                  accept=".csv, application/vnd.openxmlformats-officedocument.spreadsheetml.sheet, application/vnd.ms-excel"
                  className="hidden"
                  ref={file2InputRef}
                  onChange={handleFile2Change}
                />
                <button
                  onClick={() => file2InputRef.current?.click()}
                  className="inline-flex items-center px-4 py-2 border border-transparent text-sm font-medium rounded-md shadow-sm text-white bg-green-600 hover:bg-green-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-green-500"
                >
                  <Upload className="mr-2 -ml-1 h-4 w-4" />
                  {file2 ? '重新选择' : '选择文件'}
                </button>
              </div>
            </div>
            {file2 && (
              <div className="mt-4 text-sm text-green-700 flex items-center">
                <span className="font-medium mr-2">已选择:</span> {file2.name}
              </div>
            )}
          </div>

          {/* Error Message */}
          {error && (
            <div className="rounded-md bg-red-50 p-4">
              <div className="flex">
                <div className="flex-shrink-0">
                  <AlertCircle className="h-5 w-5 text-red-400" aria-hidden="true" />
                </div>
                <div className="ml-3">
                  <h3 className="text-sm font-medium text-red-800">发生错误</h3>
                  <div className="mt-2 text-sm text-red-700">
                    <p>{error}</p>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Success Message */}
          {success && (
            <div className="rounded-md bg-green-50 p-4">
              <div className="flex">
                <div className="flex-shrink-0">
                  <Download className="h-5 w-5 text-green-400" aria-hidden="true" />
                </div>
                <div className="ml-3">
                  <h3 className="text-sm font-medium text-green-800">处理成功！</h3>
                  <div className="mt-2 text-sm text-green-700">
                    <p>合并后的文件已自动开始下载。</p>
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Action Button */}
          <div className="flex justify-center pt-4">
            <button
              onClick={processFiles}
              disabled={!file1 || !file2 || isProcessing}
              className={`inline-flex items-center px-8 py-3 border border-transparent text-base font-medium rounded-full shadow-sm text-white transition-all ${
                !file1 || !file2 || isProcessing
                  ? 'bg-gray-400 cursor-not-allowed'
                  : 'bg-indigo-600 hover:bg-indigo-700 hover:shadow-lg transform hover:-translate-y-0.5'
              }`}
            >
              {isProcessing ? (
                <>
                  <svg className="animate-spin -ml-1 mr-3 h-5 w-5 text-white" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
                    <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
                    <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
                  </svg>
                  处理中...
                </>
              ) : (
                '开始融合并下载'
              )}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
