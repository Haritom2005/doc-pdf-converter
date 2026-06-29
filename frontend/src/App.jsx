import React, { useState } from 'react';

function App() {
  const [file, setFile] = useState(null);
  const [conversionType, setConversionType] = useState('doc2pdf'); 
  const [loading, setLoading] = useState(false);
  const [message, setMessage] = useState('');

  const handleFileChange = (e) => {
    setFile(e.target.files[0]);
    setMessage('');
  };

  const handleConvert = async () => {
    if (!file) {
      setMessage('Machi, muthala file-ah select pannu da!');
      return;
    }
    setLoading(true);
    setMessage('');

    const formData = new FormData();
    formData.append('file', file);
    formData.append('type', conversionType);

    try {
      const response = await fetch('http://127.0.0.1:8000/convert', {
        method: 'POST',
        body: formData,
      });

      // Oruvelai backend-la error adicha (Status code 400 illa 500 vandha)
      if (!response.ok) {
        try {
          const errorData = await response.json();
          // Backend tharra exact error detail-ah eduthu poduvom
          setMessage(`Backend Error: ${errorData.detail || 'Something went wrong on server!'}`);
        } catch (e) {
          setMessage(`Server Error: Received Status ${response.status} from backend.`);
        }
        return;
      }

      // Success aana file-ah download pannuvom
      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = conversionType === 'doc2pdf' 
        ? file.name.replace(/\.[^/.]+$/, "") + ".pdf"
        : file.name.replace(/\.[^/.]+$/, "") + ".docx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      setMessage('Conversion Success! 🎉');

    } catch (error) {
      // Network drop, timeout, illa Python crash aana inga varum
      setMessage(`Connection Error: ${error.message}. Is Python server running on port 8000?`);
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={{ minHeight: '100vh', backgroundColor: '#0f172a', color: 'white', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', fontFamily: 'sans-serif', padding: '20px' }}>
      <header style={{ marginBottom: '40px', textAlign: 'center' }}>
        <h1 style={{ fontSize: '2.5rem', fontWeight: 'bold', color: '#818cf8', marginBottom: '10px' }}>📄 Doc ⇄ PDF Converter</h1>
        <p style={{ color: '#94a3b8' }}>Convert your files instantly, safe and secure!</p>
      </header>

      <div style={{ backgroundColor: '#1e293b', padding: '30px', borderRadius: '16px', boxShadow: '0 20px 25px -5px rgb(0 0 0 / 0.3)', width: '100%', maxWidth: '400px', border: '1px solid #334155' }}>
        <div style={{ display: 'flex', backgroundColor: '#0f172a', padding: '4px', borderRadius: '12px', marginBottom: '24px' }}>
          <button 
            style={{ flex: 1, padding: '10px 0', fontSize: '14px', fontWeight: '500', borderRadius: '8px', cursor: 'pointer', border: 'none', backgroundColor: conversionType === 'doc2pdf' ? '#4f46e5' : 'transparent', color: conversionType === 'doc2pdf' ? 'white' : '#94a3b8', transition: 'all 0.2s' }}
            onClick={() => setConversionType('doc2pdf')}
          >
            Word to PDF
          </button>
          <button 
            style={{ flex: 1, padding: '10px 0', fontSize: '14px', fontWeight: '500', borderRadius: '8px', cursor: 'pointer', border: 'none', backgroundColor: conversionType === 'pdf2doc' ? '#4f46e5' : 'transparent', color: conversionType === 'pdf2doc' ? 'white' : '#94a3b8', transition: 'all 0.2s' }}
            onClick={() => setConversionType('pdf2doc')}
          >
            PDF to Word
          </button>
        </div>

        <div style={{ border: '2px dashed #475569', borderRadius: '12px', padding: '24px', textAlign: 'center', cursor: 'pointer', marginBottom: '24px' }}>
          <input 
            type="file" 
            id="fileInput"
            style={{ display: 'none' }} 
            accept={conversionType === 'doc2pdf' ? '.docx, .doc' : '.pdf'} 
            onChange={handleFileChange}
          />
          <label htmlFor="fileInput" style={{ cursor: 'pointer', display: 'block' }}>
            <span style={{ fontSize: '40px', display: 'block', marginBottom: '8px' }}>📁</span>
            <span style={{ color: '#818cf8', fontWeight: '600' }}>Click to upload</span> or drag and drop
          </label>
        </div>

        {file && (
          <div style={{ backgroundColor: '#0f172a', padding: '12px', borderRadius: '8px', display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: '24px', border: '1px solid #334155' }}>
            <span style={{ fontSize: '14px', textOverflow: 'ellipsis', overflow: 'hidden', whiteSpace: 'nowrap' }}>Selected: <b>{file.name}</b></span>
            <button onClick={() => setFile(null)} style={{ background: 'none', border: 'none', color: '#f87171', fontWeight: 'bold', cursor: 'pointer' }}>Remove</button>
          </div>
        )}

        <button
          onClick={handleConvert}
          disabled={loading}
          style={{ width: '100%', padding: '14px 0', borderRadius: '12px', fontWeight: 'bold', color: 'white', border: 'none', cursor: loading ? 'not-allowed' : 'pointer', backgroundColor: loading ? '#3730a3' : '#4f46e5', transition: 'all 0.2s' }}
        >
          {loading ? 'Converting... Wait Machi! ⏳' : 'Convert & Download 🚀'}
        </button>

        {message && (
          <p style={{ marginTop: '16px', textAlign: 'center', fontSize: '13px', fontWeight: '500', color: '#f59e0b', wordBreak: 'break-word', backgroundColor: '#0f172a', padding: '10px', borderRadius: '8px', border: '1px solid #451a03' }}>
            {message}
          </p>
        )}
      </div>
    </div>
  );
}

export default App;