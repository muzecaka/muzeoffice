import { uid } from '../util.js';
import { THEMES } from './slides-render.js';

export function pitchDeck() {
  const t = THEMES.indigo;
  const W = 960, H = 540;
  const text = (o) => ({ id: uid(), type: 'text', color: t.text, font: t.font, valign: 'top', ...o });
  const title = (s) => text({ x: 60, y: 30, w: W - 120, h: 80, html: `<div>${s}</div>`, fontSize: 38, bold: true, color: t.title, valign: 'middle' });
  const bullets = (items) => text({ x: 60, y: 130, w: W - 120, h: H - 170, html: `<ul>${items.map((i) => `<li>${i}</li>`).join('')}</ul>`, fontSize: 24 });
  const accentBar = () => ({ id: uid(), type: 'shape', shape: 'rect', x: 60, y: 112, w: 90, h: 5, fill: t.accent, html: '' });
  const slide = (els) => ({ id: uid(), bg: t.bg, notes: '', elements: els });
  return {
    size: { width: W, height: H },
    theme: 'indigo',
    slides: [
      slide([
        { id: uid(), type: 'shape', shape: 'ellipse', x: 640, y: -120, w: 460, h: 460, fill: '#312e81', html: '' },
        text({ x: 70, y: 170, w: 640, h: 110, html: '<div>Company Name</div>', fontSize: 58, bold: true, color: t.title, valign: 'middle' }),
        text({ x: 70, y: 285, w: 640, h: 60, html: '<div>One sentence that explains what you do</div>', fontSize: 24 }),
      ]),
      slide([title('The problem'), accentBar(), bullets(['Who has the problem?', 'How painful is it today?', 'Why existing solutions fall short'])]),
      slide([title('Our solution'), accentBar(), bullets(['What the product does', 'Key benefit #1', 'Key benefit #2'])]),
      slide([title('Market opportunity'), accentBar(), bullets(['Total market size', 'Target segment', 'Why now'])]),
      slide([title('Business model'), accentBar(), bullets(['How we make money', 'Pricing', 'Unit economics'])]),
      slide([title('Traction'), accentBar(), bullets(['Users / revenue to date', 'Growth rate', 'Notable customers or partners'])]),
      slide([title('Team'), accentBar(), bullets(['Founder — background', 'Co-founder — background', 'Key advisors'])]),
      slide([
        text({ x: 80, y: 190, w: W - 160, h: 100, html: '<div>Thank you</div>', fontSize: 56, bold: true, color: t.title, align: 'center', valign: 'middle' }),
        text({ x: 80, y: 300, w: W - 160, h: 50, html: '<div>email@company.com</div>', fontSize: 22, align: 'center' }),
      ]),
    ],
  };
}
