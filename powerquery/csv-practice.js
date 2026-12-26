// The static examples remain readable if JavaScript is disabled.
for (const box of document.querySelectorAll('[data-pq-lab]')) {
  const group = box.querySelector('.pq-buttons');
  const note = box.querySelector('.pq-result-note');
  const full = note.textContent;
  const staff = box.dataset.pqLab === 'staff';
  const partial = staff
    ? 'N列のE0013が範囲外です。12人しか入らず、合計は156行。森さんの夜勤手当を確認できません。'
    : '6列目以降が範囲外です。156行あっても、右端の夜勤手当と休日手当は取り込めません。';
  group.hidden = false;
  for (const button of group.querySelectorAll('button')) {
    button.addEventListener('click', () => {
      const limited = button.dataset.mode === 'limited';
      for (const item of group.querySelectorAll('button')) {
        item.setAttribute('aria-pressed', String(item === button));
      }
      for (const col of box.querySelectorAll('[data-col]')) {
        col.classList.toggle('pq-unread', limited && Number(col.dataset.col) >= (staff ? 2 : 1));
      }
      note.textContent = limited ? partial : full;
    });
  }
}
