import { useEffect, useState } from 'react';
import { ArrowDown, ArrowDownToLine, ArrowRight, ArrowUpRight, ChartColumn, Check, Columns2, FileSpreadsheet, FunctionSquare, Moon, Sun } from 'lucide-react';
import { sampleData } from '../../shared/sample-data';
import { workbookExamples } from '../examples';
import { useTheme } from '../theme';
import { formatNumber, regions, SalesChart, WorkbookVisual } from './WorkbookVisual';
import './landing.css';

const guides = {
  Web: { instruction: 'In an open workbook, go to Home → Add-ins. Choose More Add-ins or Advanced, then Upload My Add-in and select manifest.xml.', url: 'https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing' },
  Windows: { instruction: 'Put manifest.xml in a shared folder. Add its network path to Excel’s Trusted Add-in Catalogs, restart Excel, then select Gemini under Add-ins → Shared Folder.', url: 'https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins' },
  Mac: { instruction: 'Place manifest.xml in Excel’s wef folder, following Microsoft’s Mac instructions. Reopen Excel and select Gemini from My Add-ins.', url: 'https://learn.microsoft.com/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac' },
};

function Brand() {
  return <a className="land-brand" href="/" aria-label="Gemini for Excel home"><img src="/favicon.svg" width="32" height="32" alt="" /><span>Gemini <span>for Excel</span></span></a>;
}

function useLandingMotion() {
  useEffect(() => {
    document.documentElement.classList.add('m-enter');
    const fallback = window.setTimeout(() => document.documentElement.classList.add('m-enter-done'), 700);
    for (const file of ['motion/motion.js', 'moments/moments.js']) {
      const src = `/landing-assets/${file}`;
      if (document.querySelector(`script[src="${src}"]`)) continue;
      const script = document.createElement('script');
      script.type = 'module'; script.src = src;
      document.head.appendChild(script);
    }
    const frame = requestAnimationFrame(() => {
      if (location.hash && window.scrollY === 0) document.getElementById(location.hash.slice(1))?.scrollIntoView();
    });
    return () => { window.clearTimeout(fallback); cancelAnimationFrame(frame); };
  }, []);
}

const exampleIcons = [Columns2, FunctionSquare, ChartColumn];

function Examples() {
  const [selected, setSelected] = useState<(typeof workbookExamples)[number]>(workbookExamples[0]);
  const max = Math.max(...regions.map(region => region.total));
  return <section className="example-section land-section" id="examples" aria-labelledby="example-title">
    <div className="land-wrap section-layout">
      <div>
        <div className="section-index">01 <span>/</span> Examples</div>
        <h2 id="example-title">What can you ask?</h2>
        <p className="section-lead">Pick a task to see what it looks like with the sales workbook.</p>
        <div className="example-picker" role="group" aria-label="Workbook examples">
          {workbookExamples.map((example, i) => {
            const Icon = exampleIcons[i];
            return <button key={example.id} aria-pressed={selected.id === example.id} aria-controls="example-output" onClick={() => setSelected(example)}><Icon size={18} />{example.title}<ArrowRight className="pick-arrow" size={17} /></button>;
          })}
        </div>
      </div>
      <div className="example-report" id="example-output" aria-live="polite">
        <div className="report-top"><span><FileSpreadsheet size={16} /> Monthly sales.xlsx</span><span>Sales!A1:F9</span></div>
        <div className="report-body"><div className="report-label">Sample prompt</div><h3>“{selected.prompt}”</h3>
          {selected.id === 'compare' && <div className="region-result"><div className="report-label">Revenue by region</div>{regions.map(({ name, total }) => <div className="region-row" key={name}><span>{name}</span><strong>{formatNumber(total)}</strong><div className="region-track"><i style={{ width: `${total / max * 100}%` }} /></div></div>)}</div>}
          {selected.id === 'formula' && <table className="formula-result"><caption>First three proposed edits</caption><thead><tr><th>Cell</th><th>Current</th><th>Proposed</th></tr></thead><tbody>{sampleData.slice(1, 4).map((row, i) => <tr key={i}><td>F{i + 2}</td><td>{formatNumber(Number(row[5]))}</td><td><code>=D{i + 2}*E{i + 2}</code></td></tr>)}</tbody></table>}
          {selected.id === 'chart' && <div className="example-chart"><div className="report-label">Revenue by month · one bar per row</div><SalesChart /><div className="chart-legend"><span>North</span><span>South</span></div></div>}
        </div>
        <a className="report-link" href={`/demo?example=${selected.id}`}>Try this prompt <ArrowRight size={17} /></a>
      </div>
    </div>
  </section>;
}

function Installation() {
  const [platform, setPlatform] = useState<keyof typeof guides>('Web');
  const guide = guides[platform];
  const localHttp = location.protocol === 'http:' && ['localhost', '127.0.0.1', '[::1]'].includes(location.hostname);
  return <section id="install" className="install-section land-section" data-moment="iris-opens" data-moment-opts='{"from":"surface"}' aria-labelledby="install-title">
    <div className="land-wrap section-layout">
      <div><div className="section-index">02 <span>/</span> Installation</div>
        <h2 id="install-title">Bring Gemini<br />into Excel.</h2>
        <p className="section-lead">The manifest adds Gemini to your Home ribbon. Connect your own Gemini API key to use it with your workbooks.</p>
        <a className="btn land-cta install-download" href="/manifest.xml" download="manifest.xml"><ArrowDownToLine size={17} />Download manifest</a>
        {localHttp && <p className="local-https">For local Excel setup, run <code>npm run certs</code> and restart the server with <code>HTTPS=true</code>.</p>}
      </div>
      <div className="install-guide"><div className="platform-picker" role="group" aria-label="Choose your Excel platform">{(Object.keys(guides) as (keyof typeof guides)[]).map(name => <button key={name} aria-pressed={name === platform} aria-controls="platform-guide" onClick={() => setPlatform(name)}>{name === 'Web' ? 'Excel on the web' : name}</button>)}</div>
        <ol id="platform-guide" aria-live="polite"><li><h3>Add the manifest</h3><p>{guide.instruction}</p><a className="guide-link" href={guide.url}>Microsoft’s {platform} guide <ArrowUpRight size={14} /></a></li><li><h3>Connect your key</h3><p>Choose Home → Gemini, open Settings, and save your key from <a href="https://aistudio.google.com/apikey">Google AI Studio</a>.</p></li><li><h3>Choose what to share</h3><p>Use the whole active sheet, a selection, or no cells. Review proposed edits before applying them.</p></li></ol>
      </div>
    </div>
  </section>;
}

export function LandingPage() {
  const { theme, setTheme } = useTheme(false);
  useLandingMotion();
  return <div className="landing">
    <link rel="stylesheet" href="/landing-assets/motion/motion.css" />
    <a className="land-skip" href="#content">Skip to content</a>
    <header className="land-header nav"><div className="land-wrap land-nav"><Brand />
      <nav aria-label="Main navigation"><a href="#examples">Examples</a><a href="#install">Installation</a></nav>
      <div className="nav-actions"><button className="land-theme" aria-label={`Switch to ${theme === 'dark' ? 'light' : 'dark'} theme`} onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}>{theme === 'dark' ? <Sun size={18} /> : <Moon size={18} />}</button><a className="nav-workbook" href="/demo">Open workbook <ArrowUpRight size={16} /></a></div>
    </div></header>
    <main id="content" tabIndex={-1}>
      <section className="land-hero hero" data-enter="" data-hero="collage" aria-labelledby="hero-heading"><div className="land-wrap hero-layout">
        <div className="hero-text"><div className="section-index hero-index"><span className="index-rule" />Excel add-in</div>
          <h1 id="hero-heading">Ask your <em>worksheet.</em></h1>
          <p className="hero-lead">Ask Gemini to compare sales, write a formula, or chart the numbers in your sheet. Review the changes right inside Excel.</p>
          <div className="hero-actions"><a className="btn land-cta" href="/demo">Try the workbook <ArrowRight className="m-arrow" size={18} /></a><a className="land-link" href="#install">Install in Excel <ArrowDown size={15} /></a></div>
          <p className="hero-note"><Check size={15} /> No API key needed for the sample.</p>
        </div><WorkbookVisual />
      </div></section>
      <Examples /><Installation />
    </main>
    <footer className="land-footer"><div className="land-wrap"><Brand /><p>An independent add-in for Microsoft Excel.</p><a href="https://github.com/mohdshibili/gemini_for_excel">GitHub <ArrowUpRight size={15} /></a></div></footer>
  </div>;
}
