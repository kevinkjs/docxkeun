/**
 * The React binding (docxkeun/react). docxkeun has no React dependency: the component is made
 * from the React passed in, and returns what that React's createElement returns.
 */
import type * as ReactTypes from 'react';
import { describe, expect, it } from 'vitest';
import { createDocxViewerComponent, type ReactLike } from '../src/react/index.js';

// Checked by `pnpm typecheck`, never run. React 19's types accept a component only if it returns
// something React can render, so a component typed as returning `unknown` cannot be used in JSX
// (Next.js stops its build on that type error).
function withReact19Types(React: typeof ReactTypes): ReactTypes.ReactElement {
  const DocxView = createDocxViewerComponent(React);
  return React.createElement(DocxView, { file: null, className: 'doc' });
}
void withReact19Types;

describe('React binding', () => {
  it('returns the element made by the React it was given', () => {
    const made: Array<{ type: string; props: Record<string, unknown> | null }> = [];
    const react: ReactLike<{ tag: string }> = {
      createElement: (type, props) => {
        made.push({ type, props });
        return { tag: type };
      },
      useRef: (initial) => ({ current: initial }),
      useEffect: () => {},
    };
    const DocxView = createDocxViewerComponent(react);
    const element: { tag: string } = DocxView({ file: null, className: 'doc', style: { border: 'none' } });
    expect(element).toEqual({ tag: 'div' });
    expect(made[0]!.props).toMatchObject({ className: 'doc', style: { height: '100%', border: 'none' } });
  });
});
