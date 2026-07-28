let currentZoom = 1;
const MIN_ZOOM = 0.5;
const MAX_ZOOM = 2.0;
const ZOOM_STEP = 0.05;

function applyZoom() {
    const root = document.documentElement;
    root.style.setProperty('--scale-factor', currentZoom);
    document.getElementById('zoomLevel').textContent = Math.round(currentZoom * 100) + '%';
    localStorage.setItem('appZoom', currentZoom);
}

function zoomIn() {
    if (currentZoom < MAX_ZOOM) {
        currentZoom = Math.min(currentZoom + ZOOM_STEP, MAX_ZOOM);
        applyZoom();
    }
}

function zoomOut() {
    if (currentZoom > MIN_ZOOM) {
        currentZoom = Math.max(currentZoom - ZOOM_STEP, MIN_ZOOM);
        applyZoom();
    }
}

function zoomReset() {
    currentZoom = 1;
    applyZoom();
}