import { PDFArray, PDFDocument, PDFName, clip, concatTransformationMatrix, degrees,
  endPath, popGraphicsState, pushGraphicsState, rectangle } from 'pdf-lib';
import { adaptiveInkMask } from './ocrPreprocess';

export interface Alignment { turn: number; skew: number }

// Maximize ink concentrated in parallel rows. Both axes are tested because
// sideways pages have vertical rows. A projection cannot resolve a half turn.
export function estimateRows(
  imageData: Pick<ImageData, 'data' | 'width' | 'height'>,
  options?: { verticalMode?: boolean },
) {
  const { width, height } = imageData;
  const { mask } = adaptiveInkMask(imageData);
  const xs: number[] = [];
  const ys: number[] = [];
  for (let y = 0; y < height; y++) {
    const row = y * width;
    for (let x = 0; x < width; x++) {
      if (mask[row + x]) {
        xs.push(x);
        ys.push(y);
      }
    }
  }
  if (xs.length < Math.max(150, width * height * 0.002)) return;
  const bins = new Uint32Array(3 * Math.max(width, height));

  function scoreAngle(horizontal: boolean, angle: number) {
    const slope = Math.tan((angle * Math.PI) / 180);
    bins.fill(0);
    const pad = Math.max(width, height);
    for (let i = 0; i < xs.length; i++) {
      const v = horizontal ? ys[i] + xs[i] * slope : xs[i] - ys[i] * slope;
      const bin = Math.round(v) + pad;
      if (bin >= 0 && bin < bins.length) bins[bin]++;
    }
    let score = 0;
    let rows = 0;
    let active = false;
    const threshold = Math.max(6, (horizontal ? width : height) * 0.05);
    for (const count of bins) {
      score += count * count;
      if (count > threshold && !active) rows++;
      active = count > threshold;
    }
    return { angle, score, rows };
  }

  function axis(horizontal: boolean) {
    // Coarse sweep across -15..+15 degrees (step 1 deg), then 0.25 deg refinement around top peaks
    const coarse = [];
    for (let deg = -15; deg <= 15; deg++) coarse.push(scoreAngle(horizontal, deg));
    const bestCoarse = coarse.reduce((p, v) => (p.score >= v.score ? p : v));
    const scores = [...coarse];
    for (let q = -4; q <= 4; q++) {
      if (q === 0) continue;
      const fine = bestCoarse.angle + q * 0.25;
      if (Math.abs(fine) <= 15) scores.push(scoreAngle(horizontal, fine));
    }
    return scores.sort((a, b) => a.angle - b.angle);
  }

  const a = axis(true);
  const b = axis(false);
  const peak = (scores: typeof a) => scores.reduce((p, v) => (p.score >= v.score ? p : v));
  const sideways = !options?.verticalMode && peak(b).score > peak(a).score;
  const scores = sideways ? b : a;
  const best = peak(scores);
  const zeroScore = scoreAngle(!sideways, 0).score;
  if (
    best.rows < 2 ||
    Math.abs(best.angle) >= 15 ||
    (!options?.verticalMode && best.score < 1.2 * peak(sideways ? a : b).score) ||
    best.score < 1.08 * peak(scores.filter((s) => Math.abs(s.angle - best.angle) >= 2)).score
  ) {
    return;
  }
  return {
    sideways,
    skew: Math.abs(best.angle) >= 0.5 && best.score > zeroScore * 1.04 ? best.angle : 0,
  };
}

export function chooseAlignment(rows:{sideways:boolean;skew:number}, scores:number[]): Alignment | undefined {
  const [a,b]=scores;
  if (!(Math.max(a,b)>=10 && Math.max(a,b)>Math.min(a,b)*1.5+4)) return;
  const turn=(rows.sideways?90:0)+(b>a?180:0);
  if (turn || rows.skew) return {turn,skew:rows.skew};
}

export async function detectAlignment(canvas:HTMLCanvasElement, signal:AbortSignal, verticalMode = false) {
  const probe=document.createElement('canvas');
  try {
    const scale=Math.min(1,800/Math.max(canvas.width,canvas.height));
    probe.width=Math.round(canvas.width*scale);
    probe.height=Math.round(canvas.height*scale);
    const ctx=probe.getContext('2d');
    if (!ctx) return;
    ctx.drawImage(canvas,0,0,probe.width,probe.height);
    const rows=estimateRows(ctx.getImageData(0,0,probe.width,probe.height), { verticalMode });
    if (!rows || signal.aborted) return;
    const ratio=Math.min(1,1600/Math.max(canvas.width,canvas.height));
    const w=canvas.width*ratio,h=canvas.height*ratio;
    const images=[0,180].map(delta=>{
      const angle=((rows.sideways?90:0)+rows.skew+delta)*Math.PI/180;
      probe.width=Math.ceil(Math.abs(w*Math.cos(angle))+Math.abs(h*Math.sin(angle)));
      probe.height=Math.ceil(Math.abs(h*Math.cos(angle))+Math.abs(w*Math.sin(angle)));
      ctx.fillStyle='white';
      ctx.fillRect(0,0,probe.width,probe.height);
      ctx.translate(probe.width/2,probe.height/2);
      ctx.rotate(angle);
      ctx.drawImage(canvas,-w/2,-h/2,w,h);
      return probe.toDataURL('image/jpeg',0.9).split(',')[1];
    });
    const {scoreDirections}=await import('./localOcr');
    return chooseAlignment(rows,await scoreDirections(images,signal));
  } finally {
    probe.width=probe.height=0;
  }
}

// Preserve image streams and page dimensions. Clip before fitting the rotated
// crop so hidden margins never become visible. PDF y increases upwards.
export async function alignCopy(bytes:Uint8Array,index:number,{turn,skew}:Alignment) {
  const doc=await PDFDocument.load(bytes,{updateMetadata:false});
  const page=doc.getPage(index);
  const {x,y,width:w,height:h}=page.getCropBox(), media=page.getMediaBox();
  if (page.node.Annots()?.size() || page.getRotation().angle%90 ||
      !(w>0 && h>0 && x>=media.x && y>=media.y && x+w<=media.x+media.width && y+h<=media.y+media.height)) return;
  page.setRotation(degrees((page.getRotation().angle+turn+360)%360));
  if (skew) {
    const angle=-skew*Math.PI/180, c=Math.cos(angle), s=Math.sin(angle);
    const scale=1/(c+Math.abs(s)*Math.max(w/h,h/w));
    const a=c*scale,b=s*scale,cx=x+w/2,cy=y+h/2;
    const contents=page.node.Contents();
    if (!contents) return;
    if (contents instanceof PDFArray) page.node.set(PDFName.Contents,contents.clone());
    page.node.normalize();
    const context=doc.context;
    const start=context.contentStream([pushGraphicsState(),
      concatTransformationMatrix(a,b,-b,a,cx-a*cx+b*cy,cy-b*cx-a*cy),
      rectangle(x,y,w,h),clip(),endPath()]);
    if (!page.node.wrapContentStreams(context.register(start),
      context.register(context.contentStream([popGraphicsState()])))) return;
  }
  return doc.save();
}
