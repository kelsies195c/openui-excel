// The OpenUI for Excel story video: a calm product film in Excel green over a warm paper
// background. One thing at a time; sentence cards whose words resolve out of a blur; the real
// Excel on the web footage (CDP screencast, never mocked up) as cropped floating cards with soft
// layered shadows and a slow push-in; beats joined by cross-blurs. The pointer is drawn by the
// film where the real clicks went (video/capture logs them). Timeline and voice-over cues live in
// timeline.json; clips and events come from video/prep.py (public/props.json).
import React from 'react';
import {AbsoluteFill, Easing, OffthreadVideo, Sequence, continueRender, delayRender, interpolate, spring, staticFile, useCurrentFrame, useVideoConfig} from 'remotion';
import TL from './timeline.json';

export const FPS = TL.fps;
export const W = 1920;
export const H = 1080;
export const STORY_FRAMES = Math.round(TL.duration * FPS);
const fr = (s: number) => Math.round(s * FPS);
const CLAMP = {extrapolateLeft: 'clamp', extrapolateRight: 'clamp'} as const;
const OUT = Easing.bezier(0.16, 1, 0.3, 1);
const IN = Easing.bezier(0.5, 0, 0.75, 0);
const INOUT = Easing.bezier(0.45, 0, 0.25, 1);

// ---------------------------------------------------------------- palette (Excel green on warm paper)
const C = {
	canvas: '#f4f1ea',
	ink: '#1c2420',
	muted: '#7b766b',
	accent: '#217346',
	leaf: '#33a467',
	glow: '33,115,70',
	warm: '232,196,140',
};
const SANS = 'Inter, sans-serif';
const MONO = '"JetBrains Mono", monospace';

// ---------------------------------------------------------------- props (video/prep.py)
type Rect = [number, number, number, number];
type Clip = {src: string; w: number; h: number; dur: number; rect: Rect};
type Ev = {t: number; type: string; raw: number; end?: number; from?: {x: number; y: number}; to?: {x: number; y: number}; x?: number; y?: number; label?: string; id?: string; text?: string};
type Beat = {dur: number; clips: Record<string, Clip>; events: Ev[]; mouse?: {x: number; y: number}};
export type Props = Record<'loan' | 'years' | 'data' | 'follow' | 'donut' | 'objects', Beat>;
type BeatName = keyof Props;
const AT = (b: BeatName) => TL.beats[b].at;

// ---------------------------------------------------------------- fonts
const FONTS: [string, string, string][] = [
	['Inter', 'fonts/inter-latin-400-normal.woff2', '400'],
	['Inter', 'fonts/inter-latin-500-normal.woff2', '500'],
	['Inter', 'fonts/inter-latin-600-normal.woff2', '600'],
	['Inter', 'fonts/inter-latin-700-normal.woff2', '700'],
	['JetBrains Mono', 'fonts/jetbrains-mono-latin-400-normal.woff2', '400'],
	['JetBrains Mono', 'fonts/jetbrains-mono-latin-500-normal.woff2', '500'],
];
let fontsLoading: Promise<void> | null = null;
const useFonts = () => {
	const [handle] = React.useState(() => delayRender('fonts'));
	React.useEffect(() => {
		fontsLoading =
			fontsLoading ??
			Promise.all(
				FONTS.map(([family, file, weight]) =>
					new FontFace(family, `url(${staticFile(file)})`, {weight}).load().then((f) => {
						document.fonts.add(f);
					}),
				),
			).then(() => undefined);
		fontsLoading.then(() => continueRender(handle));
	}, [handle]);
};

// ---------------------------------------------------------------- motion helpers
const blurInOut = (f: number, a: number, b: number, o: {inDur?: number; outDur?: number; blur?: number; rise?: number} = {}) => {
	const {inDur = 12, outDur = 10, blur = 18, rise = 10} = o;
	const pin = interpolate(f, [a, a + inDur], [0, 1], {...CLAMP, easing: OUT});
	const pout = interpolate(f, [b - outDur, b], [0, 1], {...CLAMP, easing: IN});
	return {
		opacity: Math.min(pin * 1.5, 1) * (1 - pout),
		filter: `blur(${(blur * (1 - pin) + blur * pout).toFixed(2)}px)`,
		transform: `translateY(${(rise * (1 - pin)).toFixed(2)}px)`,
	};
};
const springIn = (f: number, at: number, fps: number, damping = 14) => spring({frame: f - at, fps, config: {damping, stiffness: 120, mass: 0.9}});

// ---------------------------------------------------------------- background
// Warm paper, a faint spreadsheet grid (wide cells, like a sheet at a distance) and two soft
// glows, green and warm; they drift slower than the cards move.
const Backdrop: React.FC = () => {
	const f = useCurrentFrame();
	const t = f / FPS;
	const line = 'rgba(28,36,32,0.045)';
	return (
		<AbsoluteFill style={{background: C.canvas}}>
			<AbsoluteFill
				style={{
					background: [
						`radial-gradient(46% 58% at ${12 + Math.sin(t / 7) * 5}% ${104 + Math.cos(t / 9) * 3}%, rgba(${C.glow},0.15), rgba(${C.glow},0) 72%)`,
						`radial-gradient(40% 50% at ${90 + Math.sin(t / 9) * 4}% ${-6 + Math.sin(t / 6) * 3}%, rgba(${C.warm},0.28), rgba(${C.warm},0) 70%)`,
						`radial-gradient(30% 40% at 60% 50%, rgba(255,255,255,0.4), rgba(255,255,255,0) 70%)`,
					].join(','),
				}}
			/>
			<AbsoluteFill
				style={{
					inset: -240,
					transform: `translate(${(-t * 5).toFixed(2)}px, ${(Math.sin(t / 6) * 8).toFixed(2)}px) scale(${(1 + 0.03 * Math.sin(t / 8)).toFixed(4)})`,
					backgroundImage: `linear-gradient(${line} 1px, transparent 1px), linear-gradient(90deg, ${line} 1px, transparent 1px)`,
					backgroundSize: '128px 40px',
					maskImage: 'radial-gradient(75% 70% at 50% 50%, black 30%, transparent 100%)',
				}}
			/>
		</AbsoluteFill>
	);
};

// ---------------------------------------------------------------- sentence cards
type Word = {w: string; accent?: boolean};
const parse = (line: string): Word[] => line.split(' ').map((w) => (w.startsWith('*') ? {w: w.slice(1), accent: true} : {w}));
const Words: React.FC<{lines: string[]; starts: number[]; end: number; size: number; weight?: number; stagger?: number; color?: string}> = ({lines, starts, end, size, weight = 600, stagger = 4, color = C.ink}) => {
	const f = useCurrentFrame();
	let k = 0;
	const total = lines.reduce((n, l) => n + parse(l).length, 0);
	return (
		<div style={{fontFamily: SANS, fontWeight: weight, fontSize: size, letterSpacing: '-0.035em', lineHeight: 1.12, color, textAlign: 'center'}}>
			{lines.map((l, li) => (
				<div key={li} style={{whiteSpace: 'nowrap'}}>
					{parse(l).map((wd, wi, arr) => {
						const i = k++;
						const st = blurInOut(f, starts[li] + wi * stagger, end - (total - i) * 1.5, {inDur: 11, outDur: 9, blur: 18, rise: 0});
						return (
							<span key={wi} style={{display: 'inline-block', marginRight: wi < arr.length - 1 ? '0.26em' : 0, color: wd.accent ? C.accent : undefined, ...st}}>
								{wd.w}
							</span>
						);
					})}
				</div>
			))}
		</div>
	);
};

// ---------------------------------------------------------------- floating cards
const SHADOW = '0 1px 2px rgba(28,36,32,0.06), 0 6px 16px rgba(28,36,32,0.07), 0 22px 54px rgba(28,36,32,0.10), 0 60px 120px rgba(24,80,50,0.10), 0 0 0 1px rgba(28,36,32,0.07)';
const Float: React.FC<{f: number; enter: number; exit: number; cx: number; cy: number; w: number; h: number; push?: number; radius?: number; z?: number; origin?: string; children: React.ReactNode}> = ({
	f,
	enter,
	exit,
	cx,
	cy,
	w,
	h,
	push = 0.045,
	radius = 20,
	z = 1,
	origin = '50% 50%',
	children,
}) => {
	const {fps} = useVideoConfig();
	if (f < enter - 2 || f > exit + 1) return null;
	const sp = springIn(f, enter, fps, 15);
	const out = interpolate(f, [exit - 10, exit], [0, 1], {...CLAMP, easing: IN});
	const p = interpolate(f, [enter, exit], [0, 1], {...CLAMP, easing: Easing.inOut(Easing.sin)});
	const blur = 16 * (1 - interpolate(f, [enter, enter + 12], [0, 1], {...CLAMP, easing: OUT})) + 16 * out;
	const drift = Math.sin((f - enter) / 55) * 4;
	const s = (0.94 + 0.06 * sp) * (1 + push * p) * (1 - 0.03 * out);
	return (
		<div
			style={{
				position: 'absolute',
				left: cx - w / 2,
				top: cy - h / 2 + drift,
				width: w,
				height: h,
				zIndex: z,
				borderRadius: radius,
				overflow: 'hidden',
				background: '#ffffff',
				boxShadow: SHADOW,
				opacity: Math.min(1, sp * 1.7) * (1 - out),
				transform: `translateY(${((1 - sp) * 40).toFixed(2)}px) scale(${s.toFixed(4)})`,
				transformOrigin: origin,
				filter: blur > 0.2 ? `blur(${blur.toFixed(2)}px)` : undefined,
			}}
		>
			{children}
		</div>
	);
};

// The pointer, where the real clicks went: glides on the logged path (in beat time), presses
// with a small green ring. `r` is the shown region in capture CSS px, `k` display px per CSS px.
const pointerAt = (B: Beat, t: number) => {
	let pos = B.mouse ?? {x: -100, y: -100};
	for (const e of B.events) {
		if (e.type !== 'glide' || e.t > t) continue;
		const end = e.end ?? e.t + (e.dur ?? 0.5);
		const p = end > e.t ? Math.min(1, (t - e.t) / (end - e.t)) : 1;
		const q = INOUT(p);
		pos = {x: e.from!.x + (e.to!.x - e.from!.x) * q, y: e.from!.y + (e.to!.y - e.from!.y) * q};
	}
	return pos;
};
const Pointer: React.FC<{B: Beat; at: number; r: Rect; k: number}> = ({B, at, r, k}) => {
	const f = useCurrentFrame();
	const t = f / FPS - at;
	const pos = pointerAt(B, t);
	const x = (pos.x - r[0]) * k;
	const y = (pos.y - r[1]) * k;
	const press = B.events.filter((e) => e.type === 'press' && e.t <= t && t - e.t < 0.6).pop();
	const pt = press ? t - press.t : 1;
	const squish = press ? 1 - 0.14 * Math.sin(Math.min(1, pt / 0.22) * Math.PI) : 1;
	return (
		<div style={{position: 'absolute', left: 0, top: 0, width: '100%', height: '100%', pointerEvents: 'none'}}>
			{press ? (
				<div
					style={{
						position: 'absolute',
						left: x - 26,
						top: y - 26,
						width: 52,
						height: 52,
						borderRadius: 26,
						border: `3px solid ${C.leaf}`,
						opacity: 0.85 * (1 - pt / 0.6),
						transform: `scale(${(0.4 + pt * 1.4).toFixed(3)})`,
					}}
				/>
			) : null}
			<svg width={34} height={40} viewBox="0 0 17 20" style={{position: 'absolute', left: x - 3, top: y - 2, transform: `scale(${squish.toFixed(3)})`, transformOrigin: '3px 2px', filter: 'drop-shadow(0 2px 4px rgba(0,0,0,0.28))'}}>
				<path d="M1.5 1.2 L1.5 15.6 L5.1 12.2 L7.6 18.2 L10.2 17.1 L7.7 11.3 L12.6 11.3 Z" fill="#ffffff" stroke="#1c2420" strokeWidth="1.1" strokeLinejoin="round" />
			</svg>
		</div>
	);
};

// A region `r` (capture CSS px) of a clip, `boxW` wide, with the pointer on top. The clip starts
// at the beat's start.
const Shot: React.FC<{beat: BeatName; P: Props; card: string; r: Rect; boxW: number; pointer?: boolean}> = ({beat, P, card, r, boxW, pointer = true}) => {
	const B = P[beat];
	const clip = B.clips[card];
	const k = boxW / r[2];
	const s = clip.w / clip.rect[2];
	return (
		<>
			<Sequence from={fr(AT(beat))} durationInFrames={Math.max(1, Math.round(clip.dur * FPS))} layout="none">
				<OffthreadVideo
					src={staticFile(clip.src)}
					muted
					style={{position: 'absolute', left: -(r[0] - clip.rect[0]) * k, top: -(r[1] - clip.rect[1]) * k, width: (clip.w * k) / s, height: (clip.h * k) / s, maxWidth: 'none'}}
				/>
			</Sequence>
			{pointer ? <Pointer B={B} at={AT(beat)} r={r} k={k} /> : null}
		</>
	);
};

// Beat time of an event, by type and label or mark id.
const tOf = (B: Beat, type: string, key: string, nth = 0) => B.events.filter((e) => e.type === type && (e.label === key || e.id === key || (e.text ?? '').startsWith(key)))[nth]?.t ?? 0;
const fb = (beat: BeatName, t: number) => fr(AT(beat) + t);

const Tag: React.FC<{a: number; b: number}> = ({a, b}) => {
	const f = useCurrentFrame();
	return (
		<div style={{position: 'absolute', left: 56, bottom: 44, fontFamily: MONO, fontSize: 19, color: C.muted, display: 'flex', alignItems: 'center', gap: 12, ...blurInOut(f, a, b, {blur: 8, rise: 0, inDur: 14, outDur: 10})}}>
			<span style={{width: 8, height: 8, borderRadius: 4, background: C.accent, opacity: 0.85}} />
			Live model · sped up
		</div>
	);
};

// ---------------------------------------------------------------- beats
const Hook: React.FC = () => {
	const f = useCurrentFrame();
	const [a, b] = TL.hook.map(fr);
	return (
		<AbsoluteFill style={{alignItems: 'center', justifyContent: 'center'}}>
			<Words lines={['What if the spreadsheet', 'was the *interface?']} starts={[a + 10, a + 30]} end={b} size={104} />
		</AbsoluteFill>
	);
};

const SHEET: Rect = [0, 124, 1020, 500];
const PANE: Rect = [1578, 180, 341, 700];
const hOf = (r: Rect, w: number) => (r[3] * w) / r[2];

// 1. A prompt, and the loan calculator streams onto a new sheet. While the prompt is typed the
// pane is the big card; from the click on Draw the sheet takes over and the pane, now showing the
// Program tab, steps aside to the right.
const PANE_SHORT: Rect = [1578, 180, 341, 500];
const lerpRect = (a: Rect, b: Rect, t: number) => a.map((v, i) => v + (b[i] - v) * t) as Rect;
const lerp = (a: number, b: number, t: number) => a + (b - a) * t;
const swap = (f: number, at: number) => interpolate(f, [at - 2, at + 16], [0, 1], {...CLAMP, easing: INOUT});
const Loan: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.loan;
	const a = fb('loan', 0);
	const b = fb('loan', B.dur);
	const t = swap(f, fb('loan', tOf(B, 'press', 'draw')));
	const pr = lerpRect(PANE_SHORT, PANE, t);
	const pw = lerp(560, 390, t);
	const sw = lerp(940, 1300, t);
	return (
		<>
			<Float f={f} enter={a + 4} exit={b} cx={lerp(560, 735, t)} cy={H / 2} w={sw} h={hOf(SHEET, sw)} push={0.04} origin="30% 40%">
				<Shot beat="loan" P={P} card="sheet" r={SHEET} boxW={sw} />
			</Float>
			<Float f={f} enter={a} exit={b} cx={lerp(1330, 1645, t)} cy={H / 2} w={pw} h={hOf(pr, pw)} radius={18} z={2} push={0.03}>
				<Shot beat="loan" P={P} card="pane" r={pr} boxW={pw} />
			</Float>
		</>
	);
};

// 2. Years 30 → 15: Excel recalculates; the payment cell's formula in the formula bar.
const Years: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.years;
	const a = fb('years', 0);
	const b = fb('years', B.dur);
	const fx = fb('years', tOf(B, 'press', 'payment')) + 3;
	const FX: Rect = [0, 86, 760, 26];
	return (
		<>
			<Float f={f} enter={a} exit={b} cx={W / 2} cy={600} w={1560} h={hOf(SHEET, 1560)} push={0.035} origin="40% 25%">
				<Shot beat="years" P={P} card="sheet" r={SHEET} boxW={1560} />
			</Float>
			<Float f={f} enter={fx} exit={b} cx={W / 2} cy={150} w={1520} h={hOf(FX, 1520)} radius={14} z={3} push={0.02}>
				<Shot beat="years" P={P} card="fx" r={FX} boxW={1520} pointer={false} />
			</Float>
		</>
	);
};

// 3. Select Data!A1:E41, "Dashboard of this": the dashboard streams onto a new sheet.
const Data: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.data;
	const a = fb('data', 0);
	const b = fb('data', B.dur);
	// from the click on Draw the wide card follows the sheet: the Data sheet, then the new sheet
	const draw = fb('data', tOf(B, 'press', 'draw'));
	const stream = draw + 6;
	const t = swap(f, draw);
	const pr = lerpRect(PANE_SHORT, PANE, t);
	const pw = lerp(560, 390, t);
	const SRC: Rect = [0, 124, 400, 520];
	return (
		<>
			<Float f={f} enter={a + 4} exit={stream + 4} cx={lerp(640, 700, t)} cy={H / 2} w={692} h={hOf(SRC, 692)} push={0.04} origin="20% 20%">
				<Shot beat="data" P={P} card="src" r={SRC} boxW={692} />
			</Float>
			<Float f={f} enter={stream - 4} exit={b} cx={735} cy={H / 2} w={1300} h={hOf(SHEET, 1300)} push={0.045} origin="30% 40%">
				<Shot beat="data" P={P} card="sheet" r={SHEET} boxW={1300} />
			</Float>
			<Float f={f} enter={a} exit={b} cx={lerp(1330, 1645, t)} cy={H / 2} w={pw} h={hOf(pr, pw)} radius={18} z={2} push={0.03}>
				<Shot beat="data" P={P} card="pane" r={pr} boxW={pw} />
			</Float>
		</>
	);
};

// 4. Revenue 240 → 2400 on the Data sheet; the dashboard follows.
const Follow: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.follow;
	const a = fb('follow', 0);
	const b = fb('follow', B.dur);
	const cut = fb('follow', TL.beats.follow.segs[0][1] - TL.beats.follow.segs[0][0]);
	const SRC: Rect = [0, 124, 400, 260];
	return (
		<>
			<Float f={f} enter={a} exit={cut + 5} cx={W / 2} cy={H / 2} w={900} h={hOf(SRC, 900)} push={0.05} origin="80% 20%">
				<Shot beat="follow" P={P} card="src" r={SRC} boxW={900} />
			</Float>
			<Float f={f} enter={cut - 3} exit={b} cx={W / 2} cy={H / 2} w={1500} h={hOf(SHEET, 1500)} push={0.04} origin="20% 35%">
				<Shot beat="follow" P={P} card="sheet" r={SHEET} boxW={1500} />
			</Float>
		</>
	);
};

// 5. Edit mode: "Make the first chart, Revenue by Region, a donut". Only that chart changes.
const Donut: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.donut;
	const a = fb('donut', 0);
	const b = fb('donut', B.dur);
	const draw = fb('donut', tOf(B, 'press', 'draw'));
	const PN: Rect = [1578, 345, 341, 320];
	return (
		<>
			<Float f={f} enter={a + 4} exit={b} cx={760} cy={H / 2} w={1360} h={hOf(SHEET, 1360)} push={0.05} origin="25% 55%">
				<Shot beat="donut" P={P} card="sheet" r={SHEET} boxW={1360} />
			</Float>
			<Float f={f} enter={a} exit={draw + 14} cx={1560} cy={H / 2 + 120} w={560} h={hOf(PN, 560)} radius={18} z={2} push={0.04}>
				<Shot beat="donut" P={P} card="pane" r={PN} boxW={560} />
			</Float>
		</>
	);
};

// 6. Native objects: the validation dropdown, the Table and its SUBTOTAL row, the chart.
const Objects: React.FC<{P: Props}> = ({P}) => {
	const f = useCurrentFrame();
	const B = P.objects;
	const a = fb('objects', 0);
	const b = fb('objects', B.dur);
	const glide = tOf(B, 'glide', 'total');
	const pan = interpolate(f, [fb('objects', glide - 0.25), fb('objects', glide + 0.75)], [0, 1], {...CLAMP, easing: INOUT});
	const top = 124 + (470 - 124) * pan;
	const r: Rect = [0, top, 700, 420];
	const fx = fb('objects', tOf(B, 'press', 'total')) + 3;
	const FX: Rect = [0, 86, 760, 26];
	return (
		<>
			<Float f={f} enter={a} exit={b} cx={W / 2} cy={570} w={1300} h={hOf(r, 1300)} push={0.03}>
				<Shot beat="objects" P={P} card="sheet" r={r} boxW={1300} />
			</Float>
			<Float f={f} enter={fx} exit={b} cx={W / 2} cy={96} w={1520} h={hOf(FX, 1520)} radius={14} z={3} push={0.02}>
				<Shot beat="objects" P={P} card="fx" r={FX} boxW={1520} pointer={false} />
			</Float>
		</>
	);
};

// 7. Why not just Copilot: two columns, one row at a time as the voice names it. The Copilot
// column is what Microsoft's own docs say (sources in NOTES.md); this add-in's column sits on a
// white card.
const ROWS: [string, string][] = [
	['Paid Microsoft 365 plan', '*Free Excel on the web'],
	['OpenAI or Anthropic models', '*Any model, open weights too'],
	['Formulas, charts, PivotTables', 'A *live *app: inputs, filters, buttons'],
	['Edits your sheets in place', '*Never writes your data'],
];
const ROW_AT = [1.6, 2.6, 3.75, 4.85]; // seconds into the beat, on the voice's words
const COL_W = 820;
const COL_H = 700;
const Column: React.FC<{side: 0 | 1; a: number; b: number}> = ({side, a, b}) => {
	const f = useCurrentFrame();
	const head = side ? 'OpenUI for *Excel' : 'Copilot in Excel';
	const bar = interpolate(f, [a + 14 + side * 4, a + 36 + side * 4], [0, 1], {...CLAMP, easing: OUT});
	const gone = interpolate(f, [b - 12, b], [1, 0], CLAMP);
	return (
		<div style={{position: 'absolute', left: 0, top: 0, width: COL_W, height: COL_H}}>
			<div style={{position: 'absolute', top: 44, width: '100%'}}>
				<Words lines={[head]} starts={[a + 6 + side * 4]} end={b} size={50} weight={700} stagger={3} color={side ? C.ink : C.muted} />
			</div>
			<div style={{position: 'absolute', top: 124, left: (COL_W - 560 * bar) / 2, width: 560 * bar, height: 4, borderRadius: 2, background: side ? C.accent : 'rgba(123,118,107,0.45)', opacity: gone}} />
			{ROWS.map((row, i) => {
				const at = fr(TL.compare[0] + ROW_AT[i]) + side * 5;
				const line = interpolate(f, [at, at + 20], [0, 1], {...CLAMP, easing: OUT});
				return (
					<React.Fragment key={i}>
						<div style={{position: 'absolute', top: 186 + i * 124, width: '100%'}}>
							<Words lines={[row[side]]} starts={[at]} end={b} size={38} weight={side ? 600 : 500} stagger={2} color={side ? C.ink : C.muted} />
						</div>
						{i < ROWS.length - 1 ? (
							<div style={{position: 'absolute', top: 186 + i * 124 + 92, left: (COL_W - 640 * line) / 2, width: 640 * line, height: 1.5, background: 'rgba(28,36,32,0.09)', opacity: gone}} />
						) : null}
					</React.Fragment>
				);
			})}
		</div>
	);
};
const Compare: React.FC = () => {
	const f = useCurrentFrame();
	const [a, b] = TL.compare.map(fr);
	const top = (H - COL_H) / 2 - 10;
	return (
		<>
			<div style={{position: 'absolute', left: W / 2 - 60 - COL_W, top}}>
				<Column side={0} a={a} b={b} />
			</div>
			<Float f={f} enter={a + 2} exit={b} cx={W / 2 + 60 + COL_W / 2} cy={top + COL_H / 2} w={COL_W} h={COL_H} push={0.015} radius={24}>
				<Column side={1} a={a} b={b} />
			</Float>
			<div style={{position: 'absolute', left: 56, bottom: 44, fontFamily: MONO, fontSize: 19, color: C.muted, display: 'flex', alignItems: 'center', gap: 12, ...blurInOut(f, a + 30, b, {blur: 8, rise: 0, inDur: 14, outDur: 10})}}>
				<span style={{width: 8, height: 8, borderRadius: 4, background: C.accent, opacity: 0.85}} />
				Copilot column: Microsoft&apos;s Copilot in Excel docs, Dec 2026
			</div>
		</>
	);
};

const Logo: React.FC = () => {
	const f = useCurrentFrame();
	const [a, b] = TL.logo.map(fr);
	const line = interpolate(f, [a + 18, a + 44], [0, 1], {...CLAMP, easing: OUT});
	const fade = interpolate(f, [b - 18, b], [0, 1], {...CLAMP, easing: IN});
	return (
		<AbsoluteFill style={{alignItems: 'center', justifyContent: 'center', opacity: 1 - fade}}>
			<div style={{display: 'flex', flexDirection: 'column', alignItems: 'center', marginTop: -40}}>
				<Words lines={['OpenUI for *Excel']} starts={[a + 4]} end={b + 30} size={132} weight={700} stagger={3} />
				<div style={{height: 5, width: 560 * line, background: C.accent, borderRadius: 3, marginTop: 16, opacity: 0.9}} />
				<div style={{marginTop: 34}}>
					<Words lines={['OpenUI Lang → native Excel']} starts={[a + 22]} end={b + 30} size={46} weight={500} stagger={3} />
				</div>
				<div style={{marginTop: 64, fontFamily: MONO, fontSize: 30, color: C.muted, ...blurInOut(f, a + 40, b + 30, {blur: 10})}}>github.com/kelsies195c/openui-excel</div>
			</div>
		</AbsoluteFill>
	);
};

// ---------------------------------------------------------------- the film
const within = (f: number, beat: BeatName, P: Props) => f >= fb(beat, 0) - 2 && f <= fb(beat, P[beat].dur) + 2;
export const Story: React.FC<Props> = (P) => {
	useFonts();
	const f = useCurrentFrame();
	return (
		<AbsoluteFill style={{background: C.canvas}}>
			<Backdrop />
			{f < fr(TL.hook[1]) + 2 ? <Hook /> : null}
			{within(f, 'loan', P) ? <Loan P={P} /> : null}
			{within(f, 'years', P) ? <Years P={P} /> : null}
			{within(f, 'data', P) ? <Data P={P} /> : null}
			{within(f, 'follow', P) ? <Follow P={P} /> : null}
			{within(f, 'donut', P) ? <Donut P={P} /> : null}
			{within(f, 'objects', P) ? <Objects P={P} /> : null}
			{f >= fr(TL.compare[0]) - 2 && f <= fr(TL.compare[1]) + 2 ? <Compare /> : null}
			{f >= fr(TL.logo[0]) - 2 ? <Logo /> : null}
			<Tag a={fb('loan', 0) + 10} b={fb('loan', P.loan.dur)} />
			<Tag a={fb('data', 0) + 10} b={fb('data', P.data.dur)} />
			<Tag a={fb('donut', 0) + 10} b={fb('donut', P.donut.dur)} />
		</AbsoluteFill>
	);
};
