import React, { useState, useRef, useEffect } from 'react';
import { TIME_CODE_MAPPINGS } from './constants';

// Le code du Worker sous forme de string pour être chargé dynamiquement via un Blob
const WORKER_CODE = `
  // Import de ExcelJS dans le scope du worker
  importScripts('https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.3.0/exceljs.min.js');

  self.onmessage = async (e) => {
    const { filesData, mappings } = e.data;

    if (!self.ExcelJS) {
      self.postMessage({ type: 'error', message: "La librairie ExcelJS n'a pas pu être chargée dans le worker." });
      return;
    }

    try {
      const combinedWorkbook = new self.ExcelJS.Workbook();
      const existingWorksheetNames = new Set();

      const sanitizeWorksheetName = (name, existingNames) => {
        let sanitized = name.replace(/[^a-zA-Z0-9]/g, '_');
        sanitized = sanitized.substring(0, 31);
        let uniqueName = sanitized;
        let suffix = 1;
        while (existingNames.has(uniqueName)) {
          const suffixStr = \`_\${suffix}\`;
          const baseLength = 31 - suffixStr.length;
          uniqueName = \`\${sanitized.substring(0, baseLength)}\${suffixStr}\`;
          suffix++;
        }
        existingNames.add(uniqueName);
        return uniqueName;
      };

      // --- 1) PRÉ-CHARGEMENT (0 -> 5%) ---
      const workItems = [];
      let totalRowsAllFiles = 0;

      for (let i = 0; i < filesData.length; i++) {
        const { name, buffer } = filesData[i];
        
        self.postMessage({ 
          type: 'progress', 
          value: Math.round(((i + 1) / filesData.length) * 5), 
          text: \`Analyse du fichier \${i + 1}/\${filesData.length} : \${name}...\` 
        });

        const workbook = new self.ExcelJS.Workbook();
        await workbook.xlsx.load(buffer);

        let totalRowsInFile = 0;
        workbook.eachSheet((sheet) => {
          totalRowsInFile += (sheet.actualRowCount || sheet.rowCount || 0);
        });

        if (totalRowsInFile === 0) totalRowsInFile = 1;

        workItems.push({ name, workbook, totalRows: totalRowsInFile });
        totalRowsAllFiles += totalRowsInFile;
      }

      if (totalRowsAllFiles === 0) totalRowsAllFiles = 1;

      // --- 2) TRAITEMENT (5 -> 95%) ---
      let globalProcessedRows = 0;

      for (let i = 0; i < workItems.length; i++) {
        const { name, workbook, totalRows } = workItems[i];
        
        self.postMessage({ 
          type: 'status', 
          text: \`Traitement du fichier \${i + 1}/\${workItems.length} : \${name}...\` 
        });

        const batchSize = totalRows < 200 ? 1 : totalRows < 2000 ? 10 : 50;
        let fileProcessedRows = 0;

        for (const worksheet of workbook.worksheets) {
            const originalFileName = name.replace(/\\.xlsx?$/, '');
            const newWorksheetName = sanitizeWorksheetName(
              \`\${originalFileName}_\${worksheet.name}\`,
              existingWorksheetNames
            );

            const newWorksheet = combinedWorkbook.addWorksheet(newWorksheetName, {
              properties: worksheet.properties,
              pageSetup: worksheet.pageSetup,
              state: worksheet.state,
              views: worksheet.views
            });

            if (worksheet.columns) {
              newWorksheet.columns = worksheet.columns.map((col) => ({
                ...col,
                width: col.width
              }));
            }

            const rowCount = worksheet.rowCount;
            for (let r = 1; r <= rowCount; r++) {
              const row = worksheet.getRow(r);
              const newRow = newWorksheet.getRow(r);

              if (row.height) newRow.height = row.height;

              row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
                const newCell = newRow.getCell(colNumber);
                const val = cell.value;
                const mapping = typeof val === 'string' ? mappings[val] : undefined;

                newCell.value = mapping !== undefined ? mapping : val;

                if (cell.style) newCell.style = cell.style;

                if (mapping !== undefined) {
                  newCell.alignment = {
                    ...(newCell.alignment || {}),
                    shrinkToFit: true,
                    wrapText: false
                  };
                }

                if (cell.richText) newCell.richText = cell.richText;
                if (cell.hyperlink) newCell.hyperlink = cell.hyperlink;
              });

              globalProcessedRows++;
              fileProcessedRows++;

              if (fileProcessedRows % batchSize === 0 || globalProcessedRows === totalRowsAllFiles) {
                 const ratio = globalProcessedRows / totalRowsAllFiles;
                 const globalProgress = 5 + ratio * 90;
                 self.postMessage({ type: 'progress', value: Math.min(95, Math.round(globalProgress)) });
              }
            }

            // Merges
            const model = worksheet.model;
            if (model && model.merges) {
              model.merges.forEach((merge) => {
                try { newWorksheet.mergeCells(merge); } catch {}
              });
            }
        }
      }

      // --- 3) GÉNÉRATION (95 -> 100%) ---
      self.postMessage({ type: 'progress', value: 96, text: 'Génération du fichier final...' });

      const buffer = await combinedWorkbook.xlsx.writeBuffer();
      
      self.postMessage({ type: 'done', buffer: buffer }, [buffer.buffer]); // Transferable

    } catch (error) {
      self.postMessage({ type: 'error', message: error.message });
    }
  };
`;

export default function App() {
  const [files, setFiles] = useState<File[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [statusText, setStatusText] = useState('');
  const [downloadUrl, setDownloadUrl] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const workerRef = useRef<Worker | null>(null);

  // Nettoyage du worker et de l'URL lors du démontage
  useEffect(() => {
    return () => {
      if (workerRef.current) {
        workerRef.current.terminate();
      }
      if (downloadUrl) {
        URL.revokeObjectURL(downloadUrl);
      }
    };
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    if (event.target.files && event.target.files.length > 0) {
      setFiles(Array.from(event.target.files));
      if (downloadUrl) URL.revokeObjectURL(downloadUrl);
      setDownloadUrl(null);
      setProgress(0);
      setStatusText('');
    }
  };

  const processFiles = async () => {
    if (files.length === 0) return;

    setIsProcessing(true);
    if (downloadUrl) URL.revokeObjectURL(downloadUrl);
    setDownloadUrl(null);
    setProgress(0);
    setStatusText('Préparation des données...');

    try {
      // 1. Lecture des fichiers en ArrayBuffer sur le thread principal
      // car on ne peut pas passer des objets File directement de manière fiable partout
      const filesData = await Promise.all(
        files.map(async (file) => ({
          name: file.name,
          buffer: await file.arrayBuffer()
        }))
      );

      // 2. Initialisation du Worker
      const blob = new Blob([WORKER_CODE], { type: 'application/javascript' });
      const workerUrl = URL.createObjectURL(blob);
      const worker = new Worker(workerUrl);
      workerRef.current = worker;

      worker.onmessage = (e) => {
        const { type, value, text, buffer, message } = e.data;

        switch (type) {
          case 'progress':
            setProgress(value);
            if (text) setStatusText(text);
            break;
          case 'status':
            setStatusText(text);
            break;
          case 'done':
            const blobResult = new Blob(
              [buffer], 
              { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
            );
            const url = URL.createObjectURL(blobResult);
            setDownloadUrl(url);
            setProgress(100);
            setStatusText('Terminé !');
            setIsProcessing(false);
            worker.terminate();
            workerRef.current = null;
            URL.revokeObjectURL(workerUrl);
            break;
          case 'error':
            console.error("Worker error:", message);
            alert('Erreur lors du traitement : ' + message);
            setIsProcessing(false);
            setStatusText('Erreur.');
            worker.terminate();
            break;
        }
      };

      worker.onerror = (e) => {
        console.error("Worker system error:", e);
        alert('Une erreur système est survenue dans le worker.');
        setIsProcessing(false);
        worker.terminate();
      };

      // 3. Envoi des données au worker
      // On envoie filesData (buffers) et les mappings
      // On marque les buffers comme "transferable" pour éviter la copie mémoire (performance)
      const transferables = filesData.map(f => f.buffer);
      worker.postMessage(
        { filesData, mappings: TIME_CODE_MAPPINGS },
        transferables
      );

    } catch (error) {
      console.error(error);
      setStatusText('Une erreur est survenue avant le lancement du traitement.');
      setIsProcessing(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 py-12 px-4 sm:px-6 lg:px-8 flex flex-col items-center justify-center">
      <div className="max-w-md w-full space-y-8 bg-white p-10 rounded-xl shadow-lg">
        <div className="text-center">
          <h1 className="text-3xl font-bold text-emerald-600 mb-2">
            Planificateur Excel Pro
          </h1>
          <p className="text-slate-500 text-sm">
            Fusionnez et remplacez les codes horaires de vos plannings automatiquement.
          </p>
        </div>

        <div className="space-y-6">
          {/* File Upload Area */}
          <div 
            className={`border-2 border-dashed rounded-lg p-8 text-center cursor-pointer transition-colors ${
              files.length > 0 ? 'border-emerald-400 bg-emerald-50' : 'border-slate-300 hover:border-emerald-400 hover:bg-slate-50'
            }`}
            onClick={() => fileInputRef.current?.click()}
          >
            <input
              type="file"
              ref={fileInputRef}
              onChange={handleFileChange}
              accept=".xlsx, .xls"
              multiple
              className="hidden"
            />
            <div className="space-y-2">
              <svg className="mx-auto h-12 w-12 text-slate-400" stroke="currentColor" fill="none" viewBox="0 0 48 48" aria-hidden="true">
                <path d="M28 8H12a4 4 0 00-4 4v20m32-12v8m0 0v8a4 4 0 01-4 4H12a4 4 0 01-4-4v-4m32-4l-3.172-3.172a4 4 0 00-5.656 0L28 28M8 32l9.172-9.172a4 4 0 015.656 0L28 28m0 0l4 4m4-24h8m-4-4v8m-12 4h.02" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
              <div className="text-sm text-slate-600">
                {files.length > 0 ? (
                  <span className="font-medium text-emerald-600">{files.length} fichier(s) sélectionné(s)</span>
                ) : (
                  <span>Cliquez pour sélectionner vos fichiers Excel</span>
                )}
              </div>
              <p className="text-xs text-slate-400">Format .xlsx ou .xls</p>
            </div>
          </div>

          {/* Processing Button */}
          {files.length > 0 && !downloadUrl && (
            <div>
              <button
                onClick={processFiles}
                disabled={isProcessing}
                className={`w-full flex justify-center py-3 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white 
                  ${isProcessing 
                    ? 'bg-slate-400 cursor-not-allowed' 
                    : 'bg-blue-600 hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500'
                  } transition-colors`}
              >
                {isProcessing ? 'Traitement en cours...' : 'Traiter les fichiers'}
              </button>
              <p className="mt-3 text-xs text-amber-600 text-center px-2 leading-relaxed">
                <span className="font-semibold">Note :</span> Le traitement de gros fichiers peut prendre jusqu'à 5 minutes. Veuillez patienter.
              </p>
            </div>
          )}

          {/* Progress Bar */}
          {(isProcessing || progress > 0) && !downloadUrl && (
            <div className="w-full space-y-2">
              <div className="flex justify-between text-xs text-slate-500">
                <span className="truncate max-w-[70%]">{statusText}</span>
                <span>{progress}%</span>
              </div>
              <div className="w-full bg-slate-200 rounded-full h-2.5 overflow-hidden">
                <div 
                  className="bg-blue-600 h-2.5 rounded-full transition-all duration-100 ease-out" 
                  style={{ width: `${progress}%` }}
                ></div>
              </div>
            </div>
          )}

          {/* Download Button */}
          {downloadUrl && (
            <div className="space-y-4 animate-fade-in">
              <div className="rounded-md bg-green-50 p-4">
                <div className="flex">
                  <div className="flex-shrink-0">
                    <svg className="h-5 w-5 text-green-400" xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 20" fill="currentColor" aria-hidden="true">
                      <path fillRule="evenodd" d="M10 18a8 8 0 100-16 8 8 0 000 16zm3.707-9.293a1 1 0 00-1.414-1.414L9 10.586 7.707 9.293a1 1 0 00-1.414 1.414l2 2a1 1 0 001.414 0l4-4z" clipRule="evenodd" />
                    </svg>
                  </div>
                  <div className="ml-3">
                    <h3 className="text-sm font-medium text-green-800">Traitement terminé avec succès</h3>
                  </div>
                </div>
              </div>
              
              <a
                href={downloadUrl}
                download="Planning_Combine.xlsx"
                className="w-full flex justify-center items-center py-3 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white bg-emerald-600 hover:bg-emerald-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-emerald-500 transition-colors"
              >
                <svg className="mr-2 -ml-1 h-5 w-5" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"></path>
                </svg>
                Télécharger le fichier combiné
              </a>

              <button
                onClick={() => {
                    setFiles([]);
                    if (downloadUrl) URL.revokeObjectURL(downloadUrl);
                    setDownloadUrl(null);
                    setProgress(0);
                }}
                className="w-full text-center text-sm text-slate-500 hover:text-slate-700 underline mt-2"
              >
                Traiter d'autres fichiers
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}