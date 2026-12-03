import sharp from "sharp";
const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 128 128"><rect width="128" height="128" rx="24" fill="#0f1b2d"/><rect x="30" y="26" width="58" height="76" rx="6" fill="#fff"/><rect x="40" y="40" width="38" height="6" rx="3" fill="#9fb0c4"/><rect x="40" y="54" width="38" height="6" rx="3" fill="#9fb0c4"/><rect x="40" y="68" width="24" height="6" rx="3" fill="#9fb0c4"/><circle cx="88" cy="90" r="24" fill="#1d5fd1"/><path d="M88 76v15l10 6" stroke="#fff" stroke-width="6" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
for (const s of [16, 32, 64, 80, 128]) await sharp(Buffer.from(svg)).resize(s, s).png().toFile(`../src/assets/icon-${s}.png`);
console.log("icons done");
