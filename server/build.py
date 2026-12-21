# Rebuilds server/Code.gs = calculation engine (js/engine.js) + server code. Run after changing either.
import pathlib
r=pathlib.Path(__file__).resolve().parent
eng=(r.parent/'js'/'engine.js').read_text()
(r/'Code.gs').write_text("/* ---- Calculation engine (same file the browser uses) ---- */\n"+eng+"\n"+(r/'server.part.gs').read_text())
print('built Code.gs',len((r/'Code.gs').read_text()),'chars')
