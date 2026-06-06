import { useRef, useState, useCallback } from 'react';
import { PowerPointViewer } from 'pptx-react-viewer';
import 'pptx-react-viewer/styles';
import './App.css';

export default function App() {
  const viewerRef = useRef(null);
  const [content, setContent] = useState(null);
  const [fileName, setFileName] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [slideIndex, setSlideIndex] = useState(0);

  const loadFile = useCallback((file) => {
    if (!file || !file.name.endsWith('.pptx')) {
      alert('Please select a .pptx file');
      return;
    }
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (e) => setContent(e.target.result);
    reader.readAsArrayBuffer(file);
  }, []);

  const handleFileInput = (e) => {
    if (e.target.files[0]) loadFile(e.target.files[0]);
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) loadFile(file);
  };

  const handleDragOver = (e) => { e.preventDefault(); setIsDragging(true); };
  const handleDragLeave = () => setIsDragging(false);

  const handleSave = async () => {
    if (viewerRef.current) {
      const bytes = await viewerRef.current.getContent();
      const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName || 'presentation.pptx';
      a.click();
      URL.revokeObjectURL(url);
    }
  };

  if (!content) {
    return (
      <div className="landing">
        <div className="landing-inner">
          <div className="logo-mark">
            <svg width="48" height="48" viewBox="0 0 48 48" fill="none">
              <rect width="48" height="48" rx="12" fill="#D4522A"/>
              <rect x="10" y="10" width="28" height="20" rx="2" fill="white" opacity="0.9"/>
              <rect x="10" y="33" width="28" height="3" rx="1.5" fill="white" opacity="0.5"/>
              <rect x="10" y="38" width="18" height="3" rx="1.5" fill="white" opacity="0.3"/>
            </svg>
          </div>
          <h1 className="landing-title">PPTX Viewer</h1>
          <p className="landing-sub">Open and present your PowerPoint files in the browser</p>

          <div
            className={`drop-zone ${isDragging ? 'dragging' : ''}`}
            onDrop={handleDrop}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
          >
            <div className="drop-icon">
              <svg width="40" height="40" viewBox="0 0 40 40" fill="none">
                <path d="M20 6v20M12 18l8-8 8 8" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round"/>
                <path d="M6 30h28" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round"/>
              </svg>
            </div>
            <p className="drop-label">Drop your <strong>.pptx</strong> file here</p>
            <p className="drop-sub">or</p>
            <label className="file-btn">
              Browse file
              <input type="file" accept=".pptx" onChange={handleFileInput} hidden />
            </label>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="viewer-shell">
      <header className="topbar">
        <div className="topbar-left">
          <svg width="28" height="28" viewBox="0 0 48 48" fill="none">
            <rect width="48" height="48" rx="10" fill="#D4522A"/>
            <rect x="10" y="10" width="28" height="20" rx="2" fill="white" opacity="0.9"/>
          </svg>
          <span className="topbar-filename">{fileName}</span>
        </div>
        <div className="topbar-right">
          <button className="topbar-btn" onClick={handleSave}>
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
              <path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>
            </svg>
            Download
          </button>
          <button className="topbar-btn secondary" onClick={() => { setContent(null); setFileName(''); }}>
            Open new
          </button>
        </div>
      </header>
      <div className="viewer-wrap">
        <PowerPointViewer
          ref={viewerRef}
          content={content}
          canEdit={true}
          onActiveSlideChange={setSlideIndex}
        />
      </div>
    </div>
  );
}
