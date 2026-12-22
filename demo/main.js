import katex from 'katex';
import 'katex/dist/katex.min.css'; // KaTeX's fonts, for the page
import katexCss from 'katex/dist/katex.min.css?inline'; // its styles, for the slides
import { showPptx } from '../src/index.js';

// The decks the screenshot tests use. (Written out one by one: that is how
// Vite finds the files to put beside the built page.)
const SAMPLES = {
  Showcase: new URL('../test/fixtures/showcase.pptx', import.meta.url),
  'Shapes and colours': new URL('../test/fixtures/shapes-and-colours.pptx', import.meta.url),
  'Text, bullets and notes': new URL('../test/fixtures/text-and-bullets.pptx', import.meta.url),
  Table: new URL('../test/fixtures/table.pptx', import.meta.url),
};

const [file, sample, notes, go, message, slides] = ['file', 'sample', 'notes', 'go', 'message', 'slides']
  .map((id) => document.getElementById(id));

let shown = null; // the open deck: `{ name, read, viewer }`
let asked = 0;

// Show a deck; `read()` gives its bytes, now and when the notes are switched.
async function show(name, read) {
  const turn = (asked += 1);
  message.textContent = `Opening ${name}…`;
  let text;
  try {
    const viewer = await showPptx(await read(), slides, { notes: notes.checked, katex, katexCss });
    if (turn !== asked) return;
    shown = { name, read, viewer };
    const count = viewer.deck.slides.length;
    go.max = count;
    go.value = 1;
    text = `${name}: ${count} ${count === 1 ? 'slide' : 'slides'}`;
  } catch (error) {
    text = `Could not open ${name}. ${error.message}`;
  }
  if (turn === asked) message.textContent = text;
}

const showFile = (chosen) => {
  sample.value = '';
  return show(chosen.name, async () => chosen);
};

const showSample = (name) => {
  file.value = '';
  return show(name, async () => {
    const answer = await fetch(SAMPLES[name]);
    if (!answer.ok) throw new Error('The sample could not be loaded.');
    return answer.arrayBuffer();
  });
};

sample.append(new Option('Choose…', ''), ...Object.keys(SAMPLES).map((name) => new Option(name)));
sample.options[0].disabled = true;

file.addEventListener('change', () => file.files[0] && showFile(file.files[0]));
sample.addEventListener('change', () => showSample(sample.value));
notes.addEventListener('change', () => shown && show(shown.name, shown.read));
go.addEventListener('change', () => shown?.viewer.goToSlide(go.valueAsNumber));

// A file dropped anywhere on the page.
const dropping = (on) => document.body.classList.toggle('is-dropping', on);
document.addEventListener('dragover', (event) => {
  event.preventDefault();
  dropping(true);
});
document.addEventListener('dragleave', (event) => {
  if (!event.relatedTarget) dropping(false);
});
document.addEventListener('drop', (event) => {
  event.preventDefault();
  dropping(false);
  const dropped = event.dataTransfer.files[0];
  if (!dropped) return;
  file.value = '';
  showFile(dropped);
});

for (const control of [file, sample, notes, go]) control.disabled = false;
sample.selectedIndex = 1; // the first sample, to start with
showSample(sample.value);
