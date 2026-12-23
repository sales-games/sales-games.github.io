// Живой экран «Дракона» в рамке телевизора. Пока он не загрузился (или на телефоне), видна картинка.
const tv = document.getElementById('tv');
const pay = document.getElementById('pay');
const sum = document.getElementById('sum');
const rub = (n) => `${Math.round(n).toLocaleString('ru-RU')} ₽`;
let frame = null;
let ready = false;
let waiting = false; // нажали раньше, чем экран загрузился

function start() {
  if (frame) return;
  frame = document.createElement('iframe');
  frame.title = 'Живой экран игры «Победи дракона»';
  frame.src = 'dragon/?embed';
  tv.append(frame);
}
const send = (demo = 'pay') => frame.contentWindow.postMessage({ demo }, location.origin);
let again = 0; // когда предложить новую игру: героям нужно время добить дракона

pay.addEventListener('click', () => {
  if (ready) { send(again && Date.now() > again ? 'again' : 'pay'); return; }
  waiting = true;
  sum.textContent = 'Загружаю экран…';
  start();
});
window.addEventListener('message', (e) => {
  if (e.origin !== location.origin || !frame || e.source !== frame.contentWindow || e.data?.demo !== 'state') return;
  const { total, plan } = e.data;
  ready = true;
  tv.classList.add('live');
  if (waiting) { waiting = false; send(); return; }
  const won = total >= plan;
  again = won ? again || Date.now() + 9000 : 0;
  const text = won ? `План дня выполнен: ${rub(total)}` : `Сегодня ${rub(total)} из ${rub(plan)}`;
  if (sum.textContent !== text) sum.textContent = text;
  pay.textContent = won && Date.now() > again ? 'Сыграть ещё раз' : 'Внести оплату';
});

const calm = matchMedia('(prefers-reduced-motion: reduce)').matches || navigator.connection?.saveData;
if (matchMedia('(min-width: 901px)').matches && !calm) setTimeout(start, 600);
