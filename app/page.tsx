'use client';

import { useState } from 'react';
import { Upload, FileSpreadsheet, Download, Loader2, AlertCircle } from 'lucide-react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

interface ReportStats {
  total: number;
  altered: number;
  added: number;
  removed: number;
}

export default function Home() {
  const [fileAnt, setFileAnt] = useState<File | null>(null);
  const [fileAtu, setFileAtu] = useState<File | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [statusText, setStatusText] = useState<string>('');
  const [stats, setStats] = useState<ReportStats | null>(null);

  const handleCompare = async () => {
    if (!fileAnt || !fileAtu) {
      setError('Por favor, selecione ambos os arquivos (Anterior e Atual).');
      return;
    }
    
    try {
      setLoading(true);
      setError(null);
      setStats(null);
      
      const extAnt = fileAnt.name.split('.').pop()?.toLowerCase() || '';
      const extAtu = fileAtu.name.split('.').pop()?.toLowerCase() || '';

      if (extAnt !== extAtu) {
        throw new Error('Os formatos dos arquivos devem ser idênticos (ex: ambos XLSX ou ambos PDF).');
      }

      const excelExtensions = ['xls', 'xlsx'];

      const XLSX = await import('xlsx');

      const wbSaida = XLSX.utils.book_new();
      let totalDiferencas = 0;
      const resumoData: any[] = [];
      let gTotalLines = 0;
      let gAlt = 0;
      let gNov = 0;
      let gRem = 0;

      if (excelExtensions.includes(extAnt)) {
        setStatusText('Lendo Arquivo Anterior...');
        const antBuffer = await fileAnt.arrayBuffer();
        const wbAnt = XLSX.read(antBuffer, { type: 'array', dense: true });
        
        setStatusText('Lendo Arquivo Atual...');

        const atuBuffer = await fileAtu.arrayBuffer();
        const wbAtu = XLSX.read(atuBuffer, { type: 'array', dense: true });

        setStatusText('Buscando diferenças (Detalhado)...');
        const allAbaNames = new Set([...wbAnt.SheetNames, ...wbAtu.SheetNames]);

        for (const aba of Array.from(allAbaNames).sort()) {
        setStatusText(`Processando aba: ${aba}...`);
        await new Promise(r => setTimeout(r, 10)); 

        const wsAnt = wbAnt.Sheets[aba];
        const wsAtu = wbAtu.Sheets[aba];

        const dfAnt: any[][] = wsAnt ? XLSX.utils.sheet_to_json(wsAnt, { header: 1, defval: '' }) : [];
        const dfAtu: any[][] = wsAtu ? XLSX.utils.sheet_to_json(wsAtu, { header: 1, defval: '' }) : [];

        const headerAnt = (dfAnt[0] || []).map(String);
        const headerAtu = (dfAtu[0] || []).map(String);

        const allColsSet = new Set<string>([...headerAnt, ...headerAtu]);
        const colunas = Array.from(allColsSet);

        const idxAnt: Record<string, number> = {};
        headerAnt.forEach((c, i) => idxAnt[c] = i);
        const idxAtu: Record<string, number> = {};
        headerAtu.forEach((c, i) => idxAtu[c] = i);

        // Se uma aba inteira for nova
        if (!wsAnt && wsAtu) {
            let nNov = Math.max(0, dfAtu.length - 1);
            
            const logsRows: any[][] = [];
            const outHeader = ['Situação', 'Colunas Alteradas', 'Nº Linha'];
            colunas.forEach(col => { outHeader.push(`${col} (ANTERIOR)`, `${col} (ATUAL)`); });
            logsRows.push(outHeader);

            for(let i = 1; i < dfAtu.length; i++) {
                const rowStr = ['NOVO', '', i + 1];
                colunas.forEach(col => {
                    rowStr.push('', dfAtu[i][idxAtu[col]] || '');
                });
                logsRows.push(rowStr);
            }

            gNov += nNov;
            totalDiferencas += Math.max(0, logsRows.length - 1);
            resumoData.push({ aba, nAlt: 0, nNov, nRem: 0, total: Math.max(0, logsRows.length - 1) });
            XLSX.utils.book_append_sheet(wbSaida, XLSX.utils.aoa_to_sheet(logsRows), aba.substring(0, 31));
            continue;
        }

        // Se uma aba inteira foi removida
        if (wsAnt && !wsAtu) {
            let nRem = Math.max(0, dfAnt.length - 1);

            const logsRows: any[][] = [];
            const outHeader = ['Situação', 'Colunas Alteradas', 'Nº Linha'];
            colunas.forEach(col => { outHeader.push(`${col} (ANTERIOR)`, `${col} (ATUAL)`); });
            logsRows.push(outHeader);

            for(let i = 1; i < dfAnt.length; i++) {
                const rowStr = ['REMOVIDO', '', i + 1];
                colunas.forEach(col => {
                    rowStr.push(dfAnt[i][idxAnt[col]] || '', '');
                });
                logsRows.push(rowStr);
            }
            gRem += nRem;
            totalDiferencas += Math.max(0, logsRows.length - 1);
            resumoData.push({ aba, nAlt: 0, nNov: 0, nRem, total: Math.max(0, logsRows.length - 1) });
            XLSX.utils.book_append_sheet(wbSaida, XLSX.utils.aoa_to_sheet(logsRows), aba.substring(0, 31));
            continue;
        }

        const maxLinhas = Math.max(dfAnt.length, dfAtu.length);
        const logsRows: any[][] = [];
        const outHeader = ['Situação', 'Colunas Alteradas', 'Nº Linha'];
        colunas.forEach(col => { outHeader.push(`${col} (ANTERIOR)`, `${col} (ATUAL)`); });
        logsRows.push(outHeader);

        let nAlt = 0;
        let nNov = 0;
        let nRem = 0;

        for (let i = 1; i < maxLinhas; i++) {
          if (i % 5000 === 0) {
            await new Promise(r => setTimeout(r, 0));
          }

          if (i >= dfAnt.length) {
            const rowStr = ['NOVO', '', i + 1];
            colunas.forEach(col => {
                rowStr.push('', dfAtu[i][idxAtu[col]] || '');
            });
            logsRows.push(rowStr);
            nNov++;
          } else if (i >= dfAtu.length) {
            const rowStr = ['REMOVIDO', '', i + 1];
            colunas.forEach(col => {
                rowStr.push(dfAnt[i][idxAnt[col]] || '', '');
            });
            logsRows.push(rowStr);
            nRem++;
          } else {
            const antRow = dfAnt[i];
            const atuRow = dfAtu[i];
            const colsDiff: string[] = [];
            
            for(const col of colunas) {
                const valAnt = String(idxAnt[col] !== undefined ? antRow[idxAnt[col]] || '' : '');
                const valAtu = String(idxAtu[col] !== undefined ? atuRow[idxAtu[col]] || '' : '');
                if (valAnt !== valAtu) colsDiff.push(col);
            }
            
            if (colsDiff.length > 0) {
              const rowStr = ['ALTERADO', colsDiff.join(', '), i + 1];
              colunas.forEach(col => {
                const valAnt = String(idxAnt[col] !== undefined ? antRow[idxAnt[col]] || '' : '');
                const valAtu = String(idxAtu[col] !== undefined ? atuRow[idxAtu[col]] || '' : '');
                rowStr.push(valAnt, valAtu);
              });
              logsRows.push(rowStr);
              nAlt++;
            }
          }
        }

        gTotalLines += maxLinhas - 1;
        if (logsRows.length <= 1) continue; 
        
        const numDifs = logsRows.length - 1;
        totalDiferencas += numDifs;
        gAlt += nAlt;
        gNov += nNov;
        gRem += nRem;
        resumoData.push({ aba, nAlt, nNov, nRem, total: numDifs });

        const nomeAba = aba.substring(0, 31);
        const wsComp = XLSX.utils.aoa_to_sheet(logsRows);
        XLSX.utils.book_append_sheet(wbSaida, wsComp, nomeAba);
        }
      } else {
        setStatusText('Extraindo texto do Arquivo Anterior...');
        const formDataAnt = new FormData();
        formDataAnt.append('file', fileAnt);
        const resAnt = await fetch('/api/extract-text', { method: 'POST', body: formDataAnt });
        if (!resAnt.ok) throw new Error('Falha ao processar o Arquivo Anterior');
        const dataAnt = await resAnt.json();
        const textAnt = dataAnt.text || '';

        setStatusText('Extraindo texto do Arquivo Atual...');
        const formDataAtu = new FormData();
        formDataAtu.append('file', fileAtu);
        const resAtu = await fetch('/api/extract-text', { method: 'POST', body: formDataAtu });
        if (!resAtu.ok) throw new Error('Falha ao processar o Arquivo Atual');
        const dataAtu = await resAtu.json();
        const textAtu = dataAtu.text || '';

        setStatusText('Buscando diferenças de texto...');
        const diffModule = await import('diff');
        const diffs = diffModule.diffLines(textAnt, textAtu);

        const logsRows: any[][] = [['Situação', 'Nº Ocorrências (Linhas/Parágrafos)', 'Conteúdo Modificado']];
        
        diffs.forEach(part => {
          const lines = part.value.split('\n');
          if (lines[lines.length - 1] === '') lines.pop(); 
          const numChange = lines.length;
          
          const valLimit = part.value.substring(0, 32000); 

          if (part.added) {
            logsRows.push(['NOVO', numChange, valLimit]);
            gNov += numChange;
          } else if (part.removed) {
            logsRows.push(['REMOVIDO', numChange, valLimit]);
            gRem += numChange;
          } else {
             gTotalLines += numChange;
          }
        });

        gTotalLines += (gNov + gRem);
        totalDiferencas = gNov + gRem;

        if (logsRows.length > 1) {
           const wsComp = XLSX.utils.aoa_to_sheet(logsRows);
           wsComp['!cols'] = [{ wch: 15 }, { wch: 30 }, { wch: 150 }];
           XLSX.utils.book_append_sheet(wbSaida, wsComp, 'Diferencas de Texto');
        }

        resumoData.push({ aba: 'Documento Completo', nAlt: 0, nNov: gNov, nRem: gRem, total: totalDiferencas });
      }

      setStatusText('Formatando relatório final...');

      if (totalDiferencas === 0) {
        const wsSem = XLSX.utils.aoa_to_sheet([['✅ Nenhuma diferença encontrada entre os arquivos.']]);
        XLSX.utils.book_append_sheet(wbSaida, wsSem, 'Sem Diferenças');
      } else {
        const dateStr = new Intl.DateTimeFormat('pt-BR', { 
           dateStyle: 'short', timeStyle: 'short' 
        }).format(new Date());

        const resumoBlock = [
          ['Resumo da Comparação'],
          [],
          ['Arquivo ANTERIOR', fileAnt.name],
          ['Arquivo ATUAL', fileAtu.name],
          ['Data de geração', dateStr],
          [],
          ['Aba', 'Alterados', 'Novos', 'Removidos', 'Total Diferenças']
        ];
        
        resumoData.forEach(res => {
           resumoBlock.push([res.aba, res.nAlt, res.nNov, res.nRem, res.total]);
        });
        
        const wsRes = XLSX.utils.aoa_to_sheet(resumoBlock);
        XLSX.utils.book_append_sheet(wbSaida, wsRes, 'Resumo');
        
        const sheetNames = wbSaida.SheetNames;
        const resName = sheetNames.pop()!;
        sheetNames.unshift(resName);
      }

      setStats({
        total: gTotalLines,
        altered: gAlt,
        added: gNov,
        removed: gRem
      });

      setStatusText('Aguardando local de salvamento...');
      const outArray = XLSX.write(wbSaida, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([outArray], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      
      const dataHoje = new Date().toLocaleDateString('pt-BR').replace(/\//g, '-');
      const filename = `Comparativo_LD_${dataHoje}.xlsx`;

      if ('showSaveFilePicker' in window) {
        try {
          const handle = await (window as any).showSaveFilePicker({
            suggestedName: filename,
            types: [
              {
                description: 'Excel Workbook',
                accept: {
                  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
                },
              },
            ],
          });
          setStatusText('Salvando arquivo...');
          const writable = await handle.createWritable();
          await writable.write(blob);
          await writable.close();
        } catch (saveErr: any) {
          if (saveErr.name !== 'AbortError') {
             throw new Error('Erro ao salvar o arquivo: ' + saveErr.message);
          }
        }
      } else {
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        window.URL.revokeObjectURL(url);
      }
    } catch (err: any) {
      console.error(err);
      setError(err.message || 'Ocorreu um erro durante a comparação.');
    } finally {
      setLoading(false);
      setStatusText('');
    }
  };

  return (
    <div className="min-h-screen bg-[#0F1115] text-slate-200 flex flex-col items-center py-12 px-4 sm:px-6 lg:px-8 font-sans">
      <div className="w-full max-w-3xl space-y-8 flex flex-col">
        
        {/* Header */}
        <div className="text-center space-y-2">
          <div className="inline-flex items-center justify-center w-12 h-12 bg-blue-600 rounded-lg shadow-lg shadow-blue-900/20 mb-4">
            <FileSpreadsheet className="w-7 h-7 text-white" />
          </div>
          <h1 className="text-3xl font-bold tracking-tight text-white">
            Comparador de Arquivos
          </h1>
          <p className="text-sm text-slate-500 max-w-xl mx-auto uppercase tracking-widest">
            Data Reconciliation Engine (Desempenho Otimizado)
          </p>
        </div>

        {/* Upload Cards */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          <FileUploader
            label="Arquivo Anterior"
            file={fileAnt}
            setFile={setFileAnt}
            accept="*"
          />
          <FileUploader
            label="Arquivo Atual"
            file={fileAtu}
            setFile={setFileAtu}
            accept="*"
          />
        </div>

        {/* Error Message */}
        {error && (
          <div className="flex items-center p-4 text-rose-500 bg-[#0F1115] border border-rose-500/20 rounded-xl">
            <AlertCircle className="w-5 h-5 mr-3 shrink-0" />
            <p className="text-sm font-medium">{error}</p>
          </div>
        )}

        {/* Statistics Panel */}
        <div className="bg-[#16191F] border border-slate-800 rounded-2xl p-6 shadow-xl shadow-black/20">
          <div className="flex items-center justify-between mb-6">
            <h2 className="text-sm font-semibold uppercase tracking-wider text-slate-400">Resumo da Análise</h2>
            <div className="flex items-center gap-2">
              <span className="text-[10px] text-slate-500">Status:</span>
              <span className={cn(
                "text-[10px] font-bold",
                stats ? "text-emerald-500" : "text-slate-500"
              )}>
                {stats ? "CONCLUÍDO" : "AGUARDANDO"}
              </span>
            </div>
          </div>
          <div className="grid grid-cols-2 md:grid-cols-4 gap-4 md:gap-6">
            <div className="bg-[#0F1115] p-4 rounded-xl border border-slate-800">
              <p className="text-[10px] text-slate-500 uppercase mb-1 font-bold tracking-tighter">Comparadas</p>
              <p className="text-2xl font-mono text-white">{stats ? stats.total.toLocaleString('pt-BR') : '-'}</p>
            </div>
            <div className="bg-[#0F1115] p-4 rounded-xl border border-yellow-500/20">
              <p className="text-[10px] text-yellow-500/70 uppercase mb-1 font-bold tracking-tighter">Alteradas</p>
              <p className="text-2xl font-mono text-yellow-500">{stats ? stats.altered.toLocaleString('pt-BR') : '-'}</p>
            </div>
            <div className="bg-[#0F1115] p-4 rounded-xl border border-emerald-500/20">
              <p className="text-[10px] text-emerald-500/70 uppercase mb-1 font-bold tracking-tighter">Novas</p>
              <p className="text-2xl font-mono text-emerald-500">{stats ? stats.added.toLocaleString('pt-BR') : '-'}</p>
            </div>
            <div className="bg-[#0F1115] p-4 rounded-xl border border-rose-500/20">
              <p className="text-[10px] text-rose-500/70 uppercase mb-1 font-bold tracking-tighter">Removidas</p>
              <p className="text-2xl font-mono text-rose-500">{stats ? stats.removed.toLocaleString('pt-BR') : '-'}</p>
            </div>
          </div>
        </div>

        {/* Action Button */}
        <div className="flex flex-col items-center pt-8">
          {statusText && (
            <p className="text-sm text-blue-400 mb-4 animate-pulse">
              {statusText}
            </p>
          )}
          <button
            onClick={handleCompare}
            disabled={loading || !fileAnt || !fileAtu}
            className={cn(
              "flex items-center justify-center w-full md:w-auto px-8 py-3.5 border border-transparent text-sm font-bold rounded-lg shadow-lg shadow-blue-900/20 text-white bg-blue-600 hover:bg-blue-500 transition-colors focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-offset-[#0F1115] focus:ring-blue-500",
              (loading || !fileAnt || !fileAtu) && "opacity-50 cursor-not-allowed hidden-hover shadow-none"
            )}
          >
            {loading ? (
              <>
                <Loader2 className="w-5 h-5 mr-3 animate-spin" />
                {statusText || 'Gerando Comparativo...'}
              </>
            ) : (
              <>
                <Download className="w-5 h-5 mr-2" />
                Gerar Relatório de Diferenças
              </>
            )}
          </button>
        </div>
        
      </div>

      {/* Footer */}
      <footer className="mt-16 pt-6 border-t border-slate-800 w-full max-w-3xl text-center pb-4">
        <p className="text-xs text-slate-500 font-medium tracking-wide">
          By <span className="text-slate-400">wallace Alves</span> <span className="mx-1">•</span> (21) 98132-4427 <span className="mx-1">•</span> <a href="mailto:wallacecmalves@gmail.com" className="hover:text-blue-400 transition-colors">wallacecmalves@gmail.com</a>
        </p>
      </footer>
    </div>
  );
}

function FileUploader({
  label,
  file,
  setFile,
  accept
}: {
  label: string;
  file: File | null;
  setFile: (f: File | null) => void;
  accept: string;
}) {
  return (
    <div className="bg-[#16191F] border border-slate-800 p-6 rounded-2xl flex flex-col items-center">
      <h3 className="text-sm font-semibold uppercase tracking-wider text-slate-400 mb-4 w-full text-left">
        {label}
      </h3>
      
      <label className="w-full flex-1 flex flex-col items-center justify-center p-8 border-2 border-dashed border-slate-700 bg-[#0F1115] rounded-xl hover:border-blue-500/50 transition-colors cursor-pointer group">
        <input
          type="file"
          className="hidden"
          accept={accept}
          onChange={(e) => {
            if (e.target.files && e.target.files[0]) {
              setFile(e.target.files[0]);
            }
          }}
        />
        {file ? (
          <div className="flex flex-col items-center text-center space-y-2">
            <div className="w-12 h-12 flex items-center justify-center bg-blue-600/20 text-blue-500 rounded-full mb-1">
              <FileSpreadsheet className="w-6 h-6" />
            </div>
            <div>
              <p className="text-sm text-blue-100 font-medium truncate max-w-[200px]">{file.name}</p>
              <p className="text-xs text-blue-400/60 mt-1 italic">{(file.size / 1024).toFixed(1)} KB</p>
            </div>
          </div>
        ) : (
          <div className="flex flex-col items-center text-center space-y-2 text-slate-500 group-hover:text-blue-500">
            <div className="w-12 h-12 rounded-full bg-slate-800 flex items-center justify-center mb-1 group-hover:bg-blue-600/10">
              <Upload className="w-6 h-6 text-slate-500 group-hover:text-blue-500" />
            </div>
            <p className="text-sm font-medium text-slate-400">Clique ou arraste aqui</p>
            <p className="text-xs text-slate-600 font-mono">{accept}</p>
          </div>
        )}
      </label>
      
      {file && (
        <button
          onClick={() => setFile(null)}
          className="mt-4 w-full py-2.5 bg-slate-800 hover:bg-slate-700 text-sm font-medium text-slate-300 rounded-lg transition-colors"
        >
          Substituir Arquivo
        </button>
      )}
    </div>
  );
}
