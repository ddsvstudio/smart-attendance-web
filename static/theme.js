(() => {
    const button = document.getElementById('themeToggle');
    const root = document.documentElement;

    function renderTheme() {
        const isDark = root.dataset.theme === 'dark';
        button.textContent = isDark ? '☀️ Mode Terang' : '🌙 Mode Gelap';
        button.setAttribute('aria-pressed', String(isDark));
    }

    renderTheme();
    button.addEventListener('click', () => {
        root.dataset.theme = root.dataset.theme === 'dark' ? 'light' : 'dark';
        try {
            localStorage.setItem('absensi-theme', root.dataset.theme);
        } catch (error) {
            console.warn('Preferensi tema tidak dapat disimpan di browser ini.', error);
        }
        renderTheme();
    });
})();
