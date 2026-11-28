/** SVG path data for preset geometries in a w × h box (origin top-left). */
export function geometryPath(
  geometry: string,
  w: number,
  h: number,
  adjust: Record<string, number> = {},
): string {
  const f = (n: number) => Math.round(n * 100) / 100;
  const ss = Math.min(w, h);
  switch (geometry) {
    case 'roundRect': {
      const r = Math.min(ss / 2, (ss * (adjust.adj ?? 16667)) / 100000);
      return (
        `M${f(r)} 0H${f(w - r)}A${f(r)} ${f(r)} 0 0 1 ${f(w)} ${f(r)}V${f(h - r)}` +
        `A${f(r)} ${f(r)} 0 0 1 ${f(w - r)} ${f(h)}H${f(r)}A${f(r)} ${f(r)} 0 0 1 0 ${f(h - r)}` +
        `V${f(r)}A${f(r)} ${f(r)} 0 0 1 ${f(r)} 0Z`
      );
    }
    case 'ellipse': {
      const rx = w / 2;
      const ry = h / 2;
      return `M0 ${f(ry)}A${f(rx)} ${f(ry)} 0 1 1 ${f(w)} ${f(ry)}A${f(rx)} ${f(ry)} 0 1 1 0 ${f(ry)}Z`;
    }
    case 'triangle': {
      const apex = (w * (adjust.adj ?? 50000)) / 100000;
      return `M${f(apex)} 0L${f(w)} ${f(h)}H0Z`;
    }
    case 'line':
    case 'straightConnector1':
      return `M0 0L${f(w)} ${f(h)}`;
    case 'rightArrow': {
      const shaft = (h * (adjust.adj1 ?? 50000)) / 100000;
      const head = Math.min(w, (ss * (adjust.adj2 ?? 50000)) / 100000);
      const y1 = (h - shaft) / 2;
      const y2 = y1 + shaft;
      const hx = w - head;
      return `M0 ${f(y1)}H${f(hx)}V0L${f(w)} ${f(h / 2)}L${f(hx)} ${f(h)}V${f(y2)}H0Z`;
    }
    case 'star5': {
      const cx = w / 2;
      const cy = h / 2;
      const inner = (adjust.adj ?? 19098) / 50000;
      const pts: string[] = [];
      for (let i = 0; i < 10; i++) {
        const a = -Math.PI / 2 + (i * Math.PI) / 5;
        const k = i % 2 === 0 ? 1 : inner;
        pts.push(`${f(cx + Math.cos(a) * cx * k)} ${f(cy + Math.sin(a) * cy * k)}`);
      }
      return `M${pts.join('L')}Z`;
    }
    case 'wedgeRectCallout': {
      const tx = w / 2 + (w * (adjust.adj1 ?? -20833)) / 100000;
      const ty = h / 2 + (h * (adjust.adj2 ?? 62500)) / 100000;
      if (ty > h) {
        const a = tx < w / 2 ? w * 0.2 : w * 0.65;
        return `M0 0H${f(w)}V${f(h)}H${f(a + w * 0.15)}L${f(tx)} ${f(ty)}L${f(a)} ${f(h)}H0Z`;
      }
      if (ty < 0) {
        const a = tx < w / 2 ? w * 0.2 : w * 0.65;
        return `M0 0H${f(a)}L${f(tx)} ${f(ty)}L${f(a + w * 0.15)} 0H${f(w)}V${f(h)}H0Z`;
      }
      return `M0 0H${f(w)}V${f(h)}H0Z`;
    }
    default:
      return `M0 0H${f(w)}V${f(h)}H0Z`;
  }
}

/** True for geometries drawn as an open stroke (no fill). */
export function isLinear(geometry: string): boolean {
  return (
    geometry === 'line' ||
    geometry.endsWith('Connector1') ||
    geometry.startsWith('straightConnector')
  );
}
