// SmartArt in a document.
import { oneEditor } from '../support/app.mjs';
import { file, write } from '../support/menu-word.mjs';
import { makesSmartArt } from '../support/smart-art.mjs';

oneEditor('word');

makesSmartArt({ begin: () => write('insert'), file, edge: 14 });
