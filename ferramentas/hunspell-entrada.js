// Entrada do worker do revisor: empacotada com esbuild em assets/vendor/hunspell.min.js
const { loadModule } = require('hunspell-asm');
self.GuarialHunspell = { loadModule };
