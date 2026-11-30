(() => {
  const search = document.getElementById('song-search');
  if (search) search.addEventListener('input', () => {
    const q = search.value.trim().toLocaleLowerCase('vi');
    document.querySelectorAll('.song-row').forEach(row => {
      row.style.display = row.dataset.title.includes(q) ? '' : 'none';
    });
  });

  const audio = document.getElementById('background-audio');
  const play = document.getElementById('play-toggle');
  if (!audio || !play) return;
  const ids = window.MASS_AUDIO_IDS || [];
  const names = window.MASS_AUDIO_NAMES || [];
  let current = 0;
  const setTrack = (index, autoplay=false) => {
    if (!ids.length) return;
    current = (index + ids.length) % ids.length;
    audio.src = `/files/audio/${ids[current]}`;
    const label = document.getElementById('track-name');
    if (label) label.textContent = names[current] || 'Nhạc nền';
    if (autoplay) audio.play().catch(() => {});
  };
  play.addEventListener('click', () => {
    if (!ids.length) { alert('Chưa có nhạc nền. Hãy đăng nhập quản trị và tải file MP3.'); return; }
    if (!audio.src) setTrack(current);
    if (audio.paused) audio.play().catch(() => {}); else audio.pause();
  });
  audio.addEventListener('play', () => play.textContent = 'Ⅱ');
  audio.addEventListener('pause', () => play.textContent = '▶');
  audio.addEventListener('ended', () => setTrack(current + 1, true));
  document.getElementById('next-track')?.addEventListener('click', () => setTrack(current + 1, true));
  document.getElementById('prev-track')?.addEventListener('click', () => setTrack(current - 1, true));
  document.getElementById('volume')?.addEventListener('input', e => audio.volume = Number(e.target.value));
  audio.volume = .55;
  if (ids.length) setTrack(0);
})();
