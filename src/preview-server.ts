import { createPreviewApp } from './preview';

// Pick a port with `yarn preview --port 3000` (or PREVIEW_PORT). Render gives the port to listen on in PORT;
// locally PORT is the Teams bot's port (3978), so it is only used on Render.
const flag = process.argv.slice(2).join(' ').match(/--port[= ](\d+)/)?.[1];
const port = Number(flag || process.env.PREVIEW_PORT || (process.env.RENDER ? process.env.PORT : '') || 3979);
const app = createPreviewApp();
const server = app.listen(port, () => {
  console.log(`\nBear Friends Stories preview:  http://localhost:${port}`);
  console.log(app.locals.collecting
    ? `(pilot: submitted stories are saved, STORE=${process.env.STORE})\n`
    : '(plays the same flow and card the Teams bot uses; nothing is saved)\n');
});
server.on('error', (err: NodeJS.ErrnoException) => {
  if (err.code !== 'EADDRINUSE') throw err;
  console.error(`\nPort ${port} is already in use, probably by another preview that is still running.`);
  console.error(`Stop that one (Ctrl+C in its terminal, or: kill $(lsof -t -i:${port})), or use another port: yarn preview --port 3000\n`);
  process.exit(1);
});
