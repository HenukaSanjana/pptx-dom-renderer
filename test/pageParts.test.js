import { describe, expect, test } from 'vitest';
import { cleanSlideMarkup, plainTitle } from '../src/pageParts.js';

describe('plainTitle', () => {
  test('squeezes spaces and line breaks into single spaces', () => {
    expect(plainTitle('  Hello\n   world  ')).toBe('Hello world');
  });

  test('cuts a long title to 90 characters, ending in …', () => {
    const title = plainTitle('a'.repeat(200));
    expect(title).toHaveLength(90);
    expect(title.endsWith('…')).toBe(true);
  });

  test('gives an empty string for nothing', () => {
    expect(plainTitle(undefined)).toBe('');
    expect(plainTitle(null)).toBe('');
  });
});

// cleanSlideMarkup is the safety net: whatever a .pptx file contains, a drawn
// slide must never run script or load anything from the internet.
describe('cleanSlideMarkup', () => {
  // Builds a slide-like element from markup. (Using innerHTML is fine here:
  // this is test data, not a user's file.)
  const slideFrom = (html) => {
    const root = document.createElement('div');
    root.innerHTML = html;
    cleanSlideMarkup(root);
    return root;
  };

  test('removes elements that can run code or load pages', () => {
    const root = slideFrom(`
      <script>alert(1)</script>
      <iframe src="https://example.com"></iframe>
      <object data="x.swf"></object>
      <form><input></form>
      <p>Words stay</p>`);
    expect(root.querySelector('script, iframe, object, form, input')).toBeNull();
    expect(root.textContent.trim()).toBe('Words stay');
  });

  test('removes event handlers such as onclick and onerror', () => {
    const root = slideFrom('<img src="blob:abc" onerror="alert(1)"><p onclick="alert(2)">Hi</p>');
    expect(root.querySelector('img').hasAttribute('onerror')).toBe(false);
    expect(root.querySelector('p').hasAttribute('onclick')).toBe(false);
  });

  test('removes addresses that leave the file', () => {
    const root = slideFrom(`
      <img id="web" src="https://example.com/spy.png">
      <a id="js" href="javascript:alert(1)">link</a>
      <div id="bg" style="background: url(https://example.com/a.png)"></div>`);
    expect(root.querySelector('#web').hasAttribute('src')).toBe(false);
    expect(root.querySelector('#js').hasAttribute('href')).toBe(false);
    expect(root.querySelector('#bg').hasAttribute('style')).toBe(false);
  });

  test("keeps the file's own pictures and places inside the slide", () => {
    const root = slideFrom(`
      <img id="blob" src="blob:https://example.com/1234">
      <img id="data" src="data:image/png;base64,AAAA">
      <div id="bg" style="background: url('data:image/png;base64,AAAA')"></div>
      <svg><use id="use" href="#shape-1"></use></svg>`);
    expect(root.querySelector('#blob').getAttribute('src')).toBe('blob:https://example.com/1234');
    expect(root.querySelector('#data').getAttribute('src')).toBe('data:image/png;base64,AAAA');
    expect(root.querySelector('#bg').hasAttribute('style')).toBe(true);
    expect(root.querySelector('#use').getAttribute('href')).toBe('#shape-1');
  });

  test('removes SVG parts that can hide HTML or animate addresses', () => {
    const root = slideFrom(`
      <svg>
        <foreignObject><p>hidden html</p></foreignObject>
        <a><animate attributeName="href" to="javascript:alert(1)"></animate></a>
        <rect width="10" height="10"></rect>
      </svg>`);
    expect(root.querySelector('foreignObject, animate')).toBeNull();
    expect(root.querySelector('rect')).not.toBeNull();
  });
});
