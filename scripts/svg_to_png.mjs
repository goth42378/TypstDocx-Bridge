import { createRequire } from 'node:module';
import { readFile } from 'node:fs/promises';

const require = createRequire(import.meta.url);
const sharp = require('sharp');
const [input, output, widthArg] = process.argv.slice(2);

if (input === '--engine') {
  console.log(JSON.stringify(sharp.versions));
} else {
  const jobs = input === '--batch'
    ? JSON.parse(await readFile(output, 'utf8'))
    : [{input, output, width: Number.parseInt(widthArg ?? '2200', 10)}];
  // A bounded queue keeps large embedded raster figures from competing for RAM.
  let next = 0;
  const failures = [];
  async function worker() {
    while (next < jobs.length) {
      const job = jobs[next++];
      try {
        await sharp(job.input, {density: 240})
          .resize({width: job.width, withoutEnlargement: true})
          .png({compressionLevel: 6})
          .toFile(job.output);
      } catch (err) {
        failures.push({input: job.input, error: String(err.message)});
      }
    }
  }
  await Promise.all(Array.from({length: Math.min(jobs.length, 3)}, worker));
  if (failures.length) {
    console.error(JSON.stringify(failures));
    process.exitCode = 1;
  }
}
