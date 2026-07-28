// Ctrl++ للتكبير
if (e.ctrlKey && e.key === '=') { e.preventDefault(); zoomIn(); }
// Ctrl+- للتصغير
if (e.ctrlKey && e.key === '-') { e.preventDefault(); zoomOut(); }
// Ctrl+0 لإعادة التعيين
if (e.ctrlKey && e.key === '0') { e.preventDefault(); zoomReset(); }