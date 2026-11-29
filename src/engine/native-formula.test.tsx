// @vitest-environment jsdom
import { cleanup, render, screen } from '@testing-library/react';
import { userEvent } from '@testing-library/user-event';
import { useRef } from 'react';
import { afterEach, expect, it } from 'vitest';
import type { FormulaFunctionDescriptor } from '../editor/public-host.js';
import { useNativeFormula } from './native-formula.js';

const descriptor = (name: string) => ({ name, signature: name + '(…)', description: name });

function NativeInput({ functions }: { functions: FormulaFunctionDescriptor[] }) {
  const root = useRef<HTMLDivElement>(null);
  const { onInput, onKey } = useNativeFormula({
    functions,
    includeBuiltins: false,
    root,
    onDraft: () => {},
  });
  return (
    <div ref={root}>
      <input aria-label="Formula" onInput={onInput} onKeyDown={onKey} />
    </div>
  );
}

afterEach(cleanup);

it('SE-HOST-4.1 completes host function names and aliases that contain underscores', async () => {
  const user = userEvent.setup();
  render(<NativeInput functions={[{ ...descriptor('_NET_TOTAL'), aliases: ['_NET_SUM'] }]} />);
  const input = screen.getByRole('textbox', { name: 'Formula' });
  await user.type(input, '=_NET_S{Enter}');
  expect((input as HTMLInputElement).value).toBe('=_NET_TOTAL(');
});

it('SE-HOST-4.1 accepts a current candidate when the host replaces the open catalog', async () => {
  const user = userEvent.setup();
  const view = render(<NativeInput functions={[descriptor('FOO'), descriptor('FLOOR')]} />);
  const input = screen.getByRole('textbox', { name: 'Formula' });
  await user.type(input, '=F{ArrowDown}');
  view.rerender(<NativeInput functions={[descriptor('FACTOR')]} />);
  await user.keyboard('{Enter}');
  expect((input as HTMLInputElement).value).toBe('=FACTOR(');
});

it('SE-CHROME-4.1 keeps the draft when the caret leaves the word before accepting a completion', async () => {
  const user = userEvent.setup();
  render(<NativeInput functions={[descriptor('TOTAL')]} />);
  const input = screen.getByRole('textbox', { name: 'Formula' });
  await user.type(input, '=2+TO{Home}{Enter}');
  expect((input as HTMLInputElement).value).toBe('=2+TO');
});

it('SE-CHROME-4.1 completes a formula following leading whitespace', async () => {
  const user = userEvent.setup();
  render(<NativeInput functions={[descriptor('TOTAL')]} />);
  const input = screen.getByRole('textbox', { name: 'Formula' });
  await user.type(input, '  =TO{Enter}');
  expect((input as HTMLInputElement).value).toBe('  =TOTAL(');
});
