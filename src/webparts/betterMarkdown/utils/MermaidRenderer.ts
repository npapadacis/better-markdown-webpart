import mermaid from 'mermaid';

export class MermaidRenderer {
  private isInitialized: boolean = false;
  private theme: string = 'default';

  public get initialized(): boolean {
    return this.isInitialized;
  }

  public async initialize(theme: string = 'default'): Promise<void> {
    this.theme = theme;

    try {
      mermaid.initialize({
        startOnLoad: false,
        theme: theme === 'dark' ? 'dark' : 'default',
        securityLevel: 'strict',
        flowchart: {
          htmlLabels: false,
          curve: 'basis',
          padding: 15,
          nodeSpacing: 50,
          rankSpacing: 50,
          wrappingWidth: 200
        },
        wrap: true,
        fontSize: 16,
        fontFamily: '"Segoe UI", Tahoma, Geneva, Verdana, sans-serif',
        gantt: {
          fontSize: 14
        },
        sequence: {
          wrap: true,
          width: 150
        }
      });
      this.isInitialized = true;
      console.log('Mermaid initialized successfully');
    } catch (e) {
      console.error('Error during mermaid initialization:', e);
      throw e;
    }
  }

  public async renderDiagrams(containerElement: HTMLElement, errorStyleClass: string): Promise<void> {
    const mermaidElements = containerElement.querySelectorAll('.mermaid');

    if (mermaidElements.length === 0) {
      return;
    }

    if (!this.isInitialized) {
      console.error('Mermaid not initialized');
      return;
    }

    for (let i = 0; i < mermaidElements.length; i++) {
      const element = mermaidElements[i] as HTMLElement;
      const code = element.textContent || '';

      // Skip elements that have already been rendered (contain SVG)
      if (code.includes('<svg') || code.includes('#mermaid-') && code.includes('-svg{')) {
        continue;
      }

      const id = element.id || `mermaid-${i}-${Date.now()}`;

      try {
        const result = await mermaid.render(id + '-svg', code);
        element.innerHTML = result.svg;
      } catch (e) {
        const errorMsg = (e as Error).message || 'Unknown error';
        console.error(`Error rendering diagram ${i + 1}:`, e);
        element.innerHTML = `<div class="${errorStyleClass}">Error rendering diagram: ${errorMsg}</div>`;
      }
    }
  }

  public updateTheme(newTheme: string): void {
    if (this.theme !== newTheme && this.isInitialized) {
      this.theme = newTheme;

      try {
        mermaid.initialize({
          startOnLoad: false,
          theme: newTheme === 'dark' ? 'dark' : 'default',
          securityLevel: 'strict',
          flowchart: {
            htmlLabels: false,
            curve: 'basis',
            padding: 15,
            nodeSpacing: 50,
            rankSpacing: 50,
            wrappingWidth: 200
          },
          wrap: true,
          fontSize: 16,
          fontFamily: '"Segoe UI", Tahoma, Geneva, Verdana, sans-serif',
          gantt: {
            fontSize: 14
          },
          sequence: {
            wrap: true,
            width: 150
          }
        });
      } catch (e) {
        console.error('Error updating mermaid theme:', e);
      }
    }
  }
}
