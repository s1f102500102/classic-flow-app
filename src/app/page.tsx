"use client";
import React, { useEffect, useRef, useState, useCallback } from 'react';
import { OpenSheetMusicDisplay } from 'opensheetmusicdisplay';

export default function ScorePage() {
  const containerRef = useRef<HTMLDivElement>(null);
  const [osmd, setOsmd] = useState<OpenSheetMusicDisplay | null>(null);
  const [zoom, setZoom] = useState<number>(0.5); // 初期値
  const [isScoreLoaded, setIsScoreLoaded] = useState(false);
  const [currentPage, setCurrentPage] = useState(1);
  const [totalPages, setTotalPages] = useState(1);
  const [autoAdjusted, setAutoAdjusted] = useState(false); // 自動調整済みフラグ

  // 1. 初期化
  useEffect(() => {
    if (containerRef.current && !osmd) {
      
      // ▼ オプション設定
      const options = {
        autoResize: false,
        drawTitle: true,
        pageFormat: "A4_Portrait", // 楽譜の描画ベースはA4
        drawingParameters: "compacttight", // 詰め込みモード
        drawEmptyStaves: false, 
        renderPartNames: false,
      };

      // options as any で型チェックを回避してインスタンス生成
      const newOsmd = new OpenSheetMusicDisplay(containerRef.current, options as any);

      // ▼ EngravingRules（描画ルール）の強制書き換え
      const rules = newOsmd.EngravingRules as any;

      // --- 【修正A】余白（マージン）を削る設定 ---
      // デフォルトの広い余白を削除し、用紙ギリギリまで使わせます
      rules.PageTopMargin = 5.0;
      rules.PageBottomMargin = 5.0; // これで「謎の空白」が消えます
      rules.PageLeftMargin = 5.0;
      rules.PageRightMargin = 5.0;

      // --- 【修正B】垂直スペーシングの調整 ---
      // 譜表間の距離
      rules.StaffDistance = 4.0;
      
      // 段と段の間の距離（ここを小さくすると段数が増えます！）
      // 元の 10.0 だと広すぎるので 6.0 に変更しました
      rules.SystemDistance = 6.0;
      
      // 強制的に詰める隠しパラメータ
      rules.MinSkyBottomDistBetweenSystems = 1.0; 

      // ガード（最小距離）を下げる
      rules.MinimumStaffLineDistance = 2.0;
      rules.MinimumSystemDistance = 4.0;

      // タイトル周りの余白削除
      rules.TitleTopDistance = 0.0;
      rules.TitleBottomDistance = 1.0;

      setOsmd(newOsmd);
    }
  }, [osmd]);

  // 2. 自動ズーム計算ロジック
  const performAutoFit = useCallback(() => {
    if (!containerRef.current) return;
    
    // 現在のコンテナ（画面）の高さを取得
    const containerHeight = containerRef.current.clientHeight;
    const svg = containerRef.current.querySelector('svg');
    
    if (svg && containerHeight > 0) {
      // SVGの現在の描画高さ
      const currentSvgHeight = svg.getBoundingClientRect().height;
      
      if (currentSvgHeight < 50) return;

      const fitRatio = containerHeight / currentSvgHeight;
      const targetZoom = zoom * fitRatio;

      // 補正：少しだけ余裕を持たせる（98%くらいに）＆ 上限下限ガード
      const finalZoom = Math.min(Math.max(targetZoom * 0.98, 0.3), 1.5);
      
      console.log(`Auto Fit: Ratio=${fitRatio}, NewZoom=${finalZoom}`);
      
      setZoom(finalZoom);
      setAutoAdjusted(true); // 調整完了
    }
  }, [zoom]);

  // 3. 描画処理
  const renderScore = useCallback(async () => {
    if (!osmd || !isScoreLoaded || !osmd.Sheet) return;

    try {
      osmd.Zoom = zoom;

      // Grand Pianoパートの非表示処理
      osmd.Sheet.Instruments.forEach(inst => {
        const name = (inst.NameLabel?.text || inst.IdString || "").toLowerCase();
        if (name.includes("grand")) {
          inst.Visible = false;
        }
      });

      await osmd.render();
      
      if (osmd.GraphicSheet) {
        setTotalPages(osmd.GraphicSheet.MusicPages.length);
        
        const pages = containerRef.current?.querySelectorAll('svg');
        pages?.forEach((page) => {
          page.style.width = '100%';
          page.style.height = '100%'; 
          page.style.display = 'block';
        });

        // まだ自動調整していない場合、初回レンダリング後にフィットを実行
        if (!autoAdjusted) {
          setTimeout(performAutoFit, 100);
        }
      }
    } catch (e) {
      console.warn("Render update skipped");
    }
  }, [osmd, isScoreLoaded, zoom, autoAdjusted, performAutoFit]);

  useEffect(() => {
    const timer = setTimeout(renderScore, 200);
    return () => clearTimeout(timer);
  }, [renderScore]);

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file || !osmd) return;
    try {
      setAutoAdjusted(false);
      setZoom(0.5); 
      
      const text = await file.text();
      await osmd.load(text);
      setIsScoreLoaded(true);
      setCurrentPage(1);
      setTimeout(renderScore, 100);
    } catch (e) {
      alert("読み込みエラー");
    }
  };

  return (
    <div className="flex flex-col h-screen bg-[#0f172a] text-slate-200 overflow-hidden font-sans">
      <header className="flex justify-between items-center px-6 py-4 bg-[#1e293b] border-b border-slate-700 z-20 shadow-lg shrink-0">
        <div className="flex items-center gap-4">
          <h1 className="text-2xl font-black text-blue-500 italic tracking-tighter">ClassicFlow</h1>
          <button 
            onClick={() => { setAutoAdjusted(false); setTimeout(renderScore, 100); }}
            className="text-[10px] bg-blue-600/20 text-blue-300 px-3 py-1 rounded-full border border-blue-500/30 hover:bg-blue-600/40 transition-colors"
          >
            AUTO FIT ⟳
          </button>
        </div>
        
        <div className="flex items-center gap-6">
          <div className="hidden md:flex items-center gap-3 bg-slate-900/50 px-4 py-1.5 rounded-full border border-slate-700">
            <span className="text-[10px] text-slate-400 font-bold">ZOOM</span>
            <input 
              type="range" 
              min="0.3" 
              max="1.5" 
              step="0.01" 
              value={zoom} 
              onChange={(e) => setZoom(parseFloat(e.target.value))} 
              className="w-32 accent-blue-500 cursor-pointer" 
            />
            <span className="text-xs font-mono text-blue-400 w-8 text-right">{Math.round(zoom * 100)}%</span>
          </div>

          <div className="bg-slate-800 px-4 py-1.5 rounded-full flex gap-4 text-sm font-mono border border-slate-600 shadow-inner">
            <button 
              onClick={() => setCurrentPage(p => Math.max(1, p - 1))}
              className="hover:text-blue-400 disabled:opacity-20 transition-colors"
              disabled={currentPage === 1}
            >PREV</button>
            <span className="text-blue-400 font-bold w-12 text-center">{currentPage} / {totalPages}</span>
            <button 
              onClick={() => setCurrentPage(p => Math.min(totalPages, p + 1))}
              className="hover:text-blue-400 disabled:opacity-20 transition-colors"
              disabled={currentPage === totalPages}
            >NEXT</button>
          </div>
          <input type="file" id="up" onChange={handleFileUpload} className="hidden" />
          <label htmlFor="up" className="bg-blue-600 hover:bg-blue-500 text-white px-5 py-2 rounded-lg text-xs font-bold cursor-pointer transition-all shadow-lg hover:shadow-blue-500/20 active:scale-95">OPEN</label>
        </div>
      </header>

      <main className="flex-1 flex items-center justify-center w-full h-full p-6 relative bg-[#0f172a]">
        <div 
          className="relative bg-white shadow-[0_0_100px_rgba(0,0,0,0.5)] overflow-hidden rounded-sm transition-all duration-300"
          style={{ 
            height: '85vh', 
            // 【修正C】ここをA4比率（210/297）に変更して見切れを防止
            aspectRatio: '210 / 297',
            maxWidth: '100%',
          }}
        >
          <div 
            style={{ 
              transform: `translateX(-${(currentPage - 1) * 100}%)`,
              transition: 'transform 0.5s cubic-bezier(0.2, 1, 0.3, 1)',
              width: '100%',
              height: '100%',
              display: 'flex', 
            }}
          >
            <div 
              ref={containerRef} 
              className="grid grid-flow-col auto-cols-[100%] h-full w-full" 
            />
          </div>

          <div className="absolute inset-y-0 left-0 w-24 z-10 cursor-pointer hover:bg-black/5 transition-colors group" onClick={() => setCurrentPage(p => Math.max(1, p - 1))}>
             <div className="h-full flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity">
               <span className="text-4xl text-slate-400/50">‹</span>
             </div>
          </div>
          <div className="absolute inset-y-0 right-0 w-24 z-10 cursor-pointer hover:bg-black/5 transition-colors group" onClick={() => setCurrentPage(p => Math.min(totalPages, p + 1))}>
             <div className="h-full flex items-center justify-center opacity-0 group-hover:opacity-100 transition-opacity">
               <span className="text-4xl text-slate-400/50">›</span>
             </div>
          </div>
        </div>
      </main>

      <div className="h-1 bg-slate-800 shrink-0">
        <div className="h-full bg-blue-500 transition-all duration-300 ease-out" style={{ width: `${(currentPage/totalPages)*100}%` }} />
      </div>
    </div>
  );
}