import React, { useState, useRef, useEffect } from 'react';
import { Home, Calculator, FileSpreadsheet, Users, MessageSquare, Upload, CheckCircle2, AlertTriangle, Download, Share2, X } from 'lucide-react';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { generateDailyReport } from './utils/excelGenerator';
import { parseHQData } from './utils/calcParser';

// Placeholder Components for each tab
const Dashboard = () => (
  <div className="p-4 animate-in fade-in slide-in-from-bottom-4 duration-500 space-y-4">
    <div className="flex items-center justify-between mb-2">
      <div>
        <h2 className="text-2xl font-bold text-white">현장 요약</h2>
        <p className="text-brand-grayLight text-sm">2026년 6월 7일 (수)</p>
      </div>
      <div className="bg-brand-teal/20 text-brand-tealLight px-3 py-1 rounded-full text-xs font-semibold">
        진행중
      </div>
    </div>

    {/* Quick Stats Grid */}
    <div className="grid grid-cols-2 gap-3">
      <div className="bg-gradient-to-br from-brand-navy to-brand-dark rounded-xl p-4 shadow-lg border border-slate-800">
        <div className="flex items-center justify-between mb-2">
          <FileSpreadsheet className="w-5 h-5 text-brand-accent" />
          <span className="text-xs text-brand-grayLight">금일 산출</span>
        </div>
        <p className="text-2xl font-bold text-white">3<span className="text-sm font-normal text-slate-400 ml-1">건</span></p>
      </div>
      <div className="bg-gradient-to-br from-brand-navy to-brand-dark rounded-xl p-4 shadow-lg border border-slate-800">
        <div className="flex items-center justify-between mb-2">
          <Users className="w-5 h-5 text-brand-tealLight" />
          <span className="text-xs text-brand-grayLight">금일 출역</span>
        </div>
        <p className="text-2xl font-bold text-white">12<span className="text-sm font-normal text-slate-400 ml-1">명</span></p>
      </div>
    </div>

    {/* Recent Activities or Alerts */}
    <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800 mt-4">
      <h3 className="text-sm font-bold text-white mb-3 flex items-center">
        <MessageSquare className="w-4 h-4 mr-2 text-brand-teal" />
        새로운 현장 알림
      </h3>
      <div className="space-y-3">
        <div className="bg-brand-darkest/50 p-3 rounded-lg border border-slate-700/50">
          <p className="text-sm text-slate-200 font-medium">A공구 산출서가 등록되었습니다.</p>
          <p className="text-xs text-slate-500 mt-1">방금 전</p>
        </div>
        <div className="bg-brand-darkest/50 p-3 rounded-lg border border-slate-700/50">
          <p className="text-sm text-slate-200 font-medium">내일 주입반장 구인(긴급)</p>
          <p className="text-xs text-slate-500 mt-1">1시간 전</p>
        </div>
      </div>
    </div>
  </div>
);

const CalculationPool = ({ fileData, setFileData, setActiveTab }) => {
  const [isDragging, setIsDragging] = useState(false);
  const [showSetup, setShowSetup] = useState(false);
  const [tempFileData, setTempFileData] = useState(null);
  
  // 초기 설정 상태
  const [projectName, setProjectName] = useState('');
  const [startHole, setStartHole] = useState('1');
  const [totalDepth, setTotalDepth] = useState('');
  const [totalVolume, setTotalVolume] = useState('');

  const fileInputRef = useRef(null);

  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    
    // 파일명에서 () 괄호 안의 현장명 자동 추출
    const match = file.name.match(/\(([^)]+)\)/);
    if (match && match[1]) {
      setProjectName(match[1].trim());
    }
    
    // 배열 버퍼로 읽기 (async)
    const arrayBuffer = await file.arrayBuffer();
    
    // 1. 기존 UI 업데이트를 위한 가벼운 파싱 (sheetjs)
    const wbSheetJs = XLSX.read(arrayBuffer, { type: 'array' });
    const wsname = wbSheetJs.SheetNames[0];
    const data = XLSX.utils.sheet_to_json(wbSheetJs.Sheets[wsname], { header: 1 });
    const validRows = data.filter(row => row && row.length > 0);
    const headers = validRows.length > 0 ? validRows[0] : [];
    
    // 2. 하이브리드 정밀 엔진 파싱 (ExcelJS)
    let extractedDepth = '';
    let extractedVolume = '';
    
    try {
      const wbExcelJS = new ExcelJS.Workbook();
      await wbExcelJS.xlsx.load(arrayBuffer);
      
      // [1단계] 완벽한 천공m 추출: 전개도 시트를 스캔하여 모든 공번의 실제 깊이를 다 더함
      const hqData = await parseHQData(wbExcelJS);
      let perfectTotalDepth = 0;
      if (hqData && hqData.holeList && hqData.holeList.length > 0) {
        perfectTotalDepth = hqData.holeList.reduce((acc, h) => {
          const s = typeof h.soilDepth === 'number' ? h.soilDepth : 0;
          const r = typeof h.rockDepth === 'number' ? h.rockDepth : 0;
          return acc + s + r;
        }, 0);
      }
      
      // [2단계] 색상 기반 및 M, M3 주변 저격 추출
      let colorNums = [];
      let mDepths = [];
      let cementVolumes = [];
      
      wbExcelJS.eachSheet((sheet) => {
        // 산출 시트가 아닌 갑지, 요약지, 다른 공법 시트(H-PILE 등)는 완벽히 무시
        if (!sheet.name.includes('산출') && !sheet.name.includes('JS-CGM') && !sheet.name.includes('주입')) {
          return;
        }
        
        sheet.eachRow((row) => {
          let hasM = false;
          let isCementRow = false;
          let hasM3 = false;
          let rowNumbers = [];
          
          row.eachCell((cell) => {
            const val = typeof cell.value === 'object' ? (cell.value?.result || cell.value?.value) : cell.value;
            const strVal = String(val).toUpperCase().replace(/\s+/g, '');
            
            // 칸 자체가 M 인지, 시멘트 줄인지 확인
            if (strVal === 'M') hasM = true;
            if (strVal.includes('M3')) hasM3 = true;
            if (strVal.includes('-시멘트') || strVal.includes('시멘트')) isCementRow = true;
            
            if (typeof val === 'number') {
              rowNumbers.push(val);
              
              // 배경색(주황색/노란색 계열)이 칠해진 셀인 경우 추출
              if (cell.fill && cell.fill.type === 'pattern' && cell.fill.fgColor) {
                const fg = cell.fill.fgColor;
                // 흰색이나 투명색은 제외
                const isWhite = fg.argb === 'FFFFFFFF' || fg.argb === '00000000';
                const isThemeWhite = fg.theme === 0 || fg.theme === 1;
                
                if (!isWhite && !isThemeWhite) {
                  colorNums.push(val);
                }
              }
            }
          });
          
          // M 이 있는 행에서 가장 큰 숫자를 추출, 시멘트 행에서는 가장 첫 번째 숫자(전체 루베) 추출
          if (hasM && rowNumbers.length > 0) mDepths.push(Math.max(...rowNumbers));
          if (isCementRow && hasM3 && rowNumbers.length > 0) cementVolumes.push(rowNumbers[0]);
        });
      });
      
      // 추출된 데이터 조합 및 우선순위 결정
      
      // 천공m 우선순위: 1순위(직접 더한 완벽한 값) -> 2순위(M 옆에 있는 가장 큰 숫자)
      let finalDepth = perfectTotalDepth > 0 ? perfectTotalDepth : (mDepths.length > 0 ? Math.max(...mDepths) : '');
      
      // 색상 추출 데이터 정렬 (보통 가장 큰게 천공m, 두 번째가 루베)
      colorNums.sort((a, b) => b - a);
      let colorVolume = '';
      if (colorNums.length >= 2) {
        // 천공m 값과 겹치지 않는 숫자 중 가장 큰 것을 루베로 판정
        const possibleVolume = colorNums.find(v => v !== finalDepth && v < (finalDepth || Infinity));
        if (possibleVolume) colorVolume = possibleVolume;
      } else if (colorNums.length === 1 && colorNums[0] !== finalDepth) {
        colorVolume = colorNums[0];
      }
      
      // 루베 우선순위: 1순위(시멘트 줄의 첫 번째 숫자) -> 2순위(색상 기반 추출)
      let finalVolume = (cementVolumes.length > 0 ? cementVolumes[0] : '') || colorVolume;
      
      extractedDepth = finalDepth;
      extractedVolume = finalVolume;
      
    } catch (err) {
      console.error("Hybrid parsing failed:", err);
    }
    
    setTotalDepth(extractedDepth ? Math.round(extractedDepth * 100) / 100 : '');
    setTotalVolume(extractedVolume ? Math.round(extractedVolume * 1000) / 1000 : '');
    
    setTempFileData({
      fileName: file.name,
      rows: validRows.length,
      headers: headers,
      raw: validRows,
      buffer: arrayBuffer // 원본 엑셀 파일 버퍼 보관
    });
    setShowSetup(true);
  };

  const handleSetupComplete = async () => {
    const finalFileData = {
      ...tempFileData,
      projectName,
      startHole,
      totalDepth: Number(totalDepth),
      totalVolume: Number(totalVolume)
    };
    
    try {
      // 바로 엑셀 생성 (빈 템플릿: 데이터 0개)
      await generateDailyReport({
        fileData: finalFileData,
        drillCount: 0,
        groutCount: 0,
        holeNumbers: [],
        flowSheet: 'ASG'
      });
      
      // 다운로드 완료 후 초기 상태로 리셋
      setShowSetup(false);
      setTempFileData(null);
      setFileData(null);
      setProjectName('');
      setStartHole('1');
      setTotalDepth('');
      setTotalVolume('');
    } catch (error) {
      console.error(error);
      alert('엑셀 생성 중 오류가 발생했습니다: ' + error.message);
    }
  };

  const handleCalculate = () => {
    setActiveTab('report');
  };

  return (
    <div className="p-4 animate-in fade-in slide-in-from-bottom-4 duration-500">
      <h2 className="text-2xl font-bold text-white mb-2">엑셀 자동 산출 시스템</h2>
      <p className="text-brand-grayLight text-sm mb-6">본사 산출서 양식을 업로드하면 자동으로 데이터를 추출해 일보로 변환합니다.</p>
      
      {/* 파일 업로드 전 */}
      {!fileData && !showSetup && (
        <div 
          className={`bg-brand-navy rounded-xl p-8 text-center shadow-lg border-2 border-dashed transition-colors ${isDragging ? 'border-brand-teal bg-brand-teal/10' : 'border-slate-700'}`}
          onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            if(e.dataTransfer.files && e.dataTransfer.files.length > 0) {
              fileInputRef.current.files = e.dataTransfer.files;
              handleFileUpload({ target: { files: e.dataTransfer.files } });
            }
          }}
        >
          <Upload className={`w-12 h-12 mx-auto mb-4 ${isDragging ? 'text-brand-tealLight' : 'text-brand-teal'}`} />
          <h3 className="text-lg font-medium text-white mb-2">산출서 엑셀 파일 업로드</h3>
          <p className="text-brand-grayLight text-xs mb-6 px-4">여기로 파일을 드래그하거나 아래 버튼을 눌러 파일을 선택해주세요. (.xlsx)</p>
          
          <input 
            type="file" 
            accept=".xlsx, .xls" 
            className="hidden" 
            ref={fileInputRef}
            onChange={handleFileUpload}
          />
          <button 
            onClick={() => fileInputRef.current.click()}
            className="bg-brand-teal hover:bg-brand-tealLight text-white font-medium px-6 py-2.5 rounded-lg transition-colors w-full shadow-md"
          >
            파일 선택하기
          </button>
        </div>
      )}

      {/* 셋업 모달 */}
      {showSetup && tempFileData && (
        <div className="bg-brand-navy rounded-xl p-5 shadow-lg border border-brand-accent">
          <h3 className="text-lg font-bold text-white mb-4">현장 초기 설정</h3>
          <p className="text-xs text-brand-grayLight mb-4">새로운 현장이 감지되었습니다. 일보 작성을 위한 기본값을 설정해 주세요. (추후 개별 수정 가능)</p>
          
          <div className="mb-4">
            <label className="block text-sm font-medium text-brand-grayLight mb-1">현장명 (공사명)</label>
            <input 
              type="text" 
              className="w-full bg-brand-darkest border border-slate-700 text-white rounded-lg p-2.5 focus:border-brand-teal focus:ring-1 focus:ring-brand-teal transition-colors"
              value={projectName}
              onChange={(e) => setProjectName(e.target.value)}
              placeholder="예: 월계동 주택 재건축 정비사업"
            />
          </div>

          <div className="flex gap-4 mb-6">
            <div className="flex-1">
              <label className="block text-sm font-medium text-brand-grayLight mb-1">전체 천공m</label>
              <input 
                type="number" 
                className="w-full bg-brand-darkest border border-slate-700 text-white rounded-lg p-2.5 focus:border-brand-teal focus:ring-1 focus:ring-brand-teal transition-colors"
                value={totalDepth}
                onChange={(e) => setTotalDepth(e.target.value)}
                placeholder="예: 8616"
              />
            </div>
            <div className="flex-1">
              <label className="block text-sm font-medium text-brand-grayLight mb-1">전체 주입량(루베)</label>
              <input 
                type="number" 
                step="0.001"
                className="w-full bg-brand-darkest border border-slate-700 text-white rounded-lg p-2.5 focus:border-brand-teal focus:ring-1 focus:ring-brand-teal transition-colors"
                value={totalVolume}
                onChange={(e) => setTotalVolume(e.target.value)}
                placeholder="예: 1212.524"
              />
            </div>
          </div>

          {/* 시작 공번 입력 영역 (임시 숨김 처리)
          <div className="mb-6">
            <label className="block text-sm text-slate-300 mb-1">시작 공번 (연번)</label>
            <input 
              type="number"
              min="1"
              className="w-full bg-brand-darkest border border-slate-600 text-white rounded-lg p-2 focus:border-brand-teal outline-none transition-colors"
              value={startHole}
              onChange={(e) => setStartHole(e.target.value)}
              placeholder="예: 1"
            />
          </div>
          */}
          
          <div className="bg-orange-500/10 border border-orange-500/30 rounded-lg p-3 mb-4 flex items-start">
            <AlertTriangle className="w-5 h-5 text-orange-400 mt-0.5 mr-2 flex-shrink-0" />
            <p className="text-xs text-orange-200/90 leading-relaxed">
              추출된 값이 실제 원본 산출서와 <strong>정확히 일치하는지 반드시 확인</strong>해 주세요.<br/>
              양식 형태에 따라 값이 잘못 기재될 수 있으므로, 다를 경우 직접 수정해 주시기 바랍니다.
            </p>
          </div>
          
          <button 
            onClick={handleSetupComplete}
            className="bg-brand-accent hover:bg-blue-400 text-white font-medium px-4 py-2.5 rounded-lg transition-colors w-full shadow-md"
          >
            설정 완료 및 엑셀 다운로드
          </button>
        </div>
      )}

      {/* 파일 업로드 완료 후 UI (현재 사용 안함 - 바로 다운로드 됨)
      {fileData && (
        <div className="bg-brand-navy rounded-xl p-5 shadow-lg border border-brand-teal/50">
          <div className="flex items-center mb-4">
            <CheckCircle2 className="w-6 h-6 text-brand-tealLight mr-2" />
            <h3 className="text-lg font-bold text-white">파일 업로드 성공</h3>
          </div>
          <div className="bg-brand-darkest/50 rounded-lg p-3 mb-4">
            <p className="text-sm text-slate-300"><span className="text-brand-grayLight mr-2">파일명:</span> {fileData.fileName}</p>
            <p className="text-sm text-slate-300 mt-1"><span className="text-brand-grayLight mr-2">추출된 데이터:</span> 총 {fileData.rows} 행</p>
          </div>
          
          <button 
            onClick={handleCalculate}
            className="bg-brand-accent hover:bg-blue-400 text-white font-medium px-4 py-2.5 rounded-lg transition-colors w-full shadow-md mb-2"
          >
            이 데이터로 일보 자동 작성하기
          </button>
          <button 
            onClick={() => setFileData(null)}
            className="bg-transparent border border-slate-600 text-slate-300 hover:bg-slate-800 font-medium px-4 py-2 rounded-lg transition-colors w-full"
          >
            다른 파일 업로드
          </button>
        </div>
      )}
      */}
    </div>
  );
};

const DailyReport = ({ fileData }) => {
  const [drillCount, setDrillCount] = useState('');
  const [groutCount, setGroutCount] = useState('');
  const [holeNumbers, setHoleNumbers] = useState([]);
  
  // 유량기록지 시트 설정 (로컬 스토리지 등에 저장될 값)
  const [flowSheet, setFlowSheet] = useState(localStorage.getItem('preferredFlowSheet') || 'JS CGM');

  // 개수가 변경될 때마다 입력 필드 배열 업데이트
  useEffect(() => {
    const maxCount = Math.max(Number(drillCount) || 0, Number(groutCount) || 0);
    if (maxCount > 0) {
      // 기존 입력값을 최대한 유지하면서 배열 크기 조정
      setHoleNumbers(prev => {
        const newArr = [...prev];
        
        // 처음 생성 시 시작 공번 채우기
        if (newArr.length === 0 && fileData?.startHole) {
          newArr[0] = fileData.startHole;
        }
        
        while (newArr.length < maxCount) {
          const lastHole = newArr[newArr.length - 1] || '1';
          const num = parseInt(lastHole.replace(/[^0-9]/g, '')) || 0;
          newArr.push(String(num + 1));
        }
        return newArr.slice(0, maxCount);
      });
    } else {
      setHoleNumbers([]);
    }
  }, [drillCount, groutCount, fileData]);

  const handleHoleChange = (index, value) => {
    const newArr = [...holeNumbers];
    newArr[index] = value;
    setHoleNumbers(newArr);
  };

  const handleDownload = async () => {
    if (!drillCount && !groutCount) {
      alert("천공 또는 주입 개수를 입력해주세요.");
      return;
    }
    
    try {
      await generateDailyReport({
        fileData,
        drillCount: Number(drillCount) || 0,
        groutCount: Number(groutCount) || 0,
        holeNumbers,
        flowSheet
      });
      alert("성공적으로 변환 및 다운로드 되었습니다!");
    } catch (err) {
      console.error(err);
      alert("엑셀 생성 중 오류가 발생했습니다: " + err.message);
    }
  };

  const handleFlowSheetChange = (sheet) => {
    setFlowSheet(sheet);
    localStorage.setItem('preferredFlowSheet', sheet);
  };

  return (
    <div className="p-4 animate-in fade-in slide-in-from-bottom-4 duration-500 pb-24">
      <h2 className="text-xl font-bold text-white mb-4">현장 일보 관리</h2>
      
      {fileData ? (
        <div className="space-y-4">
          <div className="bg-brand-teal/20 border border-brand-teal rounded-lg p-3">
            <p className="text-brand-tealLight text-sm font-medium flex items-center">
              <CheckCircle2 className="w-4 h-4 mr-1" />
              산출 데이터 연동 완료 ({fileData.numberingType} / 시작: {fileData.startHole})
            </p>
          </div>

          <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800">
            <h3 className="text-sm font-bold text-white mb-4">금일 작업 내역 입력</h3>
            
            <div className="flex space-x-3 mb-4">
              <div className="flex-1">
                <label className="block text-xs text-brand-grayLight mb-1">오늘 천공 개수</label>
                <input type="number" value={drillCount} onChange={e=>setDrillCount(e.target.value)} className="w-full bg-brand-darkest border border-slate-700 rounded p-2 text-white text-sm" placeholder="예: 5" />
              </div>
              <div className="flex-1">
                <label className="block text-xs text-brand-grayLight mb-1">오늘 주입 개수</label>
                <input type="number" value={groutCount} onChange={e=>setGroutCount(e.target.value)} className="w-full bg-brand-darkest border border-slate-700 rounded p-2 text-white text-sm" placeholder="예: 4" />
              </div>
            </div>

            {(drillCount > 0 || groutCount > 0) && (
              <div className="mb-4 bg-brand-darkest/50 p-3 rounded-lg border border-slate-700/50">
                <p className="text-xs text-slate-400 mb-2">자동 생성된 공번 (불규칙 시 직접 수정 가능)</p>
                <div className="grid grid-cols-2 md:grid-cols-4 gap-2 max-h-48 overflow-y-auto pr-1">
                  {holeNumbers.map((hole, idx) => (
                    <div key={idx} className="flex items-center">
                      <span className="text-slate-500 text-xs w-5">{idx+1}.</span>
                      <input 
                        type="text" 
                        value={hole} 
                        onChange={(e) => handleHoleChange(idx, e.target.value)}
                        className="flex-1 bg-brand-darkest border border-slate-600 focus:border-brand-teal rounded px-2 py-1 text-sm text-brand-tealLight outline-none" 
                      />
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>

          {/* 추후 업그레이드 시 다시 적용할 유량기록지 연동 설정 영역 
          <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800">
            <h3 className="text-sm font-bold text-white mb-3">유량기록지 연동 설정</h3>
            <p className="text-xs text-brand-grayLight mb-3">본인 계정에 저장되며, 매번 누를 필요 없이 고정됩니다.</p>
            <div className="flex flex-col space-y-2">
              {['ASG', 'JS CGM', '0.6미만 50개'].map(sheet => (
                <button
                  key={sheet}
                  onClick={() => handleFlowSheetChange(sheet)}
                  className={`py-2 px-3 rounded-lg text-sm text-left border transition-colors ${flowSheet === sheet ? 'bg-brand-accent/20 border-brand-accent text-brand-accent font-medium' : 'bg-brand-darkest border-slate-700 text-slate-400'}`}
                >
                  {sheet} 시트에 적용
                </button>
              ))}
            </div>
          </div>
          */}

          <button 
            onClick={handleDownload}
            className="bg-gradient-to-r from-brand-teal to-brand-accent text-white font-bold text-lg px-4 py-3 rounded-xl shadow-lg w-full mt-4 transform active:scale-95 transition-transform"
          >
            엑셀 문서 변환 및 다운로드
          </button>
        </div>
      ) : (
        <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800">
          <p className="text-brand-grayLight">산출서 탭에서 엑셀을 업로드하면 이곳에 일보가 자동 작성됩니다.</p>
        </div>
      )}
    </div>
  );
};

const Workforce = () => (
  <div className="p-4 animate-in fade-in slide-in-from-bottom-4 duration-500">
    <h2 className="text-xl font-bold text-white mb-4">출역 및 급여 정산</h2>
    <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800">
      <p className="text-brand-grayLight">팀원 출역 달력이 표시됩니다.</p>
    </div>
  </div>
);

const Community = () => (
  <div className="p-4 animate-in fade-in slide-in-from-bottom-4 duration-500">
    <h2 className="text-xl font-bold text-white mb-4">구인구직 & 현장 노하우</h2>
    <div className="bg-brand-navy rounded-xl p-4 shadow-lg border border-slate-800">
      <p className="text-brand-grayLight">게시판 형태의 커뮤니티 공간입니다.</p>
    </div>
  </div>
);

const isInstalledApp = () => (
  window.matchMedia?.('(display-mode: standalone)').matches
  || window.matchMedia?.('(display-mode: fullscreen)').matches
  || window.navigator.standalone === true
);

const getInstallPlatform = () => {
  const userAgent = window.navigator.userAgent;
  const isIOS = /iPad|iPhone|iPod/i.test(userAgent)
    || (window.navigator.platform === 'MacIntel' && window.navigator.maxTouchPoints > 1);

  if (isIOS) return 'ios';
  if (/Android/i.test(userAgent)) return 'android';
  return 'other';
};

const InstallShortcutPrompt = () => {
  const [installEvent, setInstallEvent] = useState(null);
  const [visible, setVisible] = useState(false);
  const [showIosSteps, setShowIosSteps] = useState(false);
  const platform = getInstallPlatform();

  useEffect(() => {
    const isMobile = /Android|iPad|iPhone|iPod/i.test(window.navigator.userAgent)
      || (window.navigator.maxTouchPoints > 1 && window.innerWidth <= 1024);
    const forcePrompt = new URLSearchParams(window.location.search).has('installPrompt');
    const dismissed = sessionStorage.getItem('grouting-hub-install-prompt-v1') === 'dismissed';

    if ((isMobile || forcePrompt) && !isInstalledApp() && (!dismissed || forcePrompt)) {
      const timer = window.setTimeout(() => setVisible(true), 900);
      return () => window.clearTimeout(timer);
    }
  }, []);

  useEffect(() => {
    const handleBeforeInstall = (event) => {
      event.preventDefault();
      setInstallEvent(event);
    };
    const handleInstalled = () => {
      setInstallEvent(null);
      setVisible(false);
    };

    window.addEventListener('beforeinstallprompt', handleBeforeInstall);
    window.addEventListener('appinstalled', handleInstalled);
    return () => {
      window.removeEventListener('beforeinstallprompt', handleBeforeInstall);
      window.removeEventListener('appinstalled', handleInstalled);
    };
  }, []);

  const dismiss = () => {
    sessionStorage.setItem('grouting-hub-install-prompt-v1', 'dismissed');
    setVisible(false);
  };

  const install = async () => {
    if (installEvent) {
      await installEvent.prompt();
      const choice = await installEvent.userChoice;
      if (choice.outcome === 'accepted') setVisible(false);
      setInstallEvent(null);
      return;
    }

    setShowIosSteps(true);
  };

  if (!visible) return null;

  const isIOS = platform === 'ios';
  const canInstall = Boolean(installEvent);

  return (
    <div className="fixed inset-0 z-[100] flex items-end justify-center bg-slate-950/70 p-3 backdrop-blur-sm" role="dialog" aria-modal="true" aria-labelledby="install-title">
      <section className="w-full max-w-md rounded-2xl border border-brand-teal/50 bg-brand-dark p-5 shadow-2xl">
        <div className="flex items-start justify-between gap-3">
          <div className="flex items-center gap-3">
            <img src="/icons/icon-192.png" alt="" className="h-14 w-14 rounded-xl shadow-lg" />
            <div>
              <p className="text-xs font-semibold text-brand-tealLight">Grouting Hub</p>
              <h2 id="install-title" className="text-lg font-bold text-white">홈 화면에 바로가기 추가</h2>
            </div>
          </div>
          <button type="button" onClick={dismiss} className="rounded-lg p-2 text-slate-400 hover:bg-slate-700 hover:text-white" aria-label="설치 안내 닫기">
            <X className="h-5 w-5" />
          </button>
        </div>

        <p className="mt-4 text-sm leading-6 text-slate-300">
          현장에서 주소를 다시 찾지 않고 휴대폰 홈 화면에서 앱처럼 바로 실행할 수 있습니다.
        </p>

        {isIOS && (
          <ol className="mt-4 space-y-2 rounded-xl bg-brand-darkest/70 p-3 text-sm text-slate-200">
            <li className="flex items-center gap-2"><Share2 className="h-4 w-4 text-brand-tealLight" /> Safari 아래쪽의 <strong>공유</strong> 버튼 누르기</li>
            <li className="pl-6">메뉴에서 <strong>홈 화면에 추가</strong> 선택</li>
            <li className="pl-6">오른쪽 위 <strong>추가</strong> 누르기</li>
          </ol>
        )}

        {!isIOS && !canInstall && showIosSteps && (
          <ol className="mt-4 space-y-2 rounded-xl bg-brand-darkest/70 p-3 text-sm text-slate-200">
            <li>1. 브라우저 오른쪽 위의 <strong>메뉴(⋮)</strong> 누르기</li>
            <li>2. <strong>앱 설치</strong> 또는 <strong>홈 화면에 추가</strong> 선택</li>
            <li>3. 표시되는 창에서 <strong>설치</strong> 누르기</li>
          </ol>
        )}

        <div className="mt-5 flex gap-2">
          <button type="button" onClick={dismiss} className="flex-1 rounded-xl border border-slate-600 px-4 py-3 text-sm font-semibold text-slate-300">
            브라우저로 계속
          </button>
          <button type="button" onClick={install} className="flex flex-1 items-center justify-center gap-2 rounded-xl bg-brand-teal px-4 py-3 text-sm font-bold text-white shadow-lg hover:bg-brand-tealLight">
            <Download className="h-4 w-4" />
            {canInstall ? '바로가기 설치' : isIOS ? '설치 방법 보기' : '설치 안내 보기'}
          </button>
        </div>
      </section>
    </div>
  );
};

function App() {
  const [activeTab, setActiveTab] = useState('home');
  const [fileData, setFileData] = useState(null);

  const tabs = [
    { id: 'home', label: '홈', icon: Home },
    { id: 'calc', label: '산출서', icon: Calculator },
    { id: 'report', label: '일보', icon: FileSpreadsheet },
    { id: 'workforce', label: '인력', icon: Users },
    { id: 'community', label: '커뮤니티', icon: MessageSquare },
  ];

  const renderContent = () => {
    switch (activeTab) {
      case 'home': return <Dashboard />;
      case 'calc': return <CalculationPool fileData={fileData} setFileData={setFileData} setActiveTab={setActiveTab} />;
      case 'report': return <DailyReport fileData={fileData} />;
      case 'workforce': return <Workforce />;
      case 'community': return <Community />;
      default: return <Dashboard />;
    }
  };

  return (
    <div className="min-h-screen bg-brand-darkest pb-20">
      <InstallShortcutPrompt />
      {/* Header */}
      <header className="bg-brand-dark sticky top-0 z-10 border-b border-slate-800 shadow-sm">
        <div className="px-4 py-3 flex items-center justify-between">
          <h1 className="text-lg font-bold text-transparent bg-clip-text bg-gradient-to-r from-brand-tealLight to-brand-accent">
            Grouting Hub
          </h1>
          <div className="w-8 h-8 bg-brand-navy rounded-full flex items-center justify-center border border-slate-700">
            <span className="text-xs text-brand-tealLight font-bold">GH</span>
          </div>
        </div>
      </header>

      {/* Main Content Area */}
      <main className="max-w-md mx-auto w-full">
        {renderContent()}
      </main>

      {/* Mobile Bottom Navigation */}
      <nav className="fixed bottom-0 left-0 right-0 bg-brand-dark border-t border-slate-800 pb-safe z-50">
        <div className="flex justify-around items-center max-w-md mx-auto">
          {tabs.map((tab) => {
            const Icon = tab.icon;
            const isActive = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                className={`flex flex-col items-center py-3 px-2 w-full transition-colors duration-200 ${
                  isActive ? 'text-brand-tealLight' : 'text-slate-500 hover:text-slate-300'
                }`}
              >
                <Icon className={`w-6 h-6 mb-1 ${isActive ? 'stroke-2' : 'stroke-[1.5]'}`} />
                <span className={`text-[10px] ${isActive ? 'font-semibold' : 'font-medium'}`}>
                  {tab.label}
                </span>
              </button>
            );
          })}
        </div>
      </nav>
    </div>
  );
}

export default App;
