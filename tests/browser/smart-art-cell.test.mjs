// SmartArt in a sheet.
import { oneEditor } from '../support/app.mjs';
import { file, write } from '../support/menu-cell.mjs';
import { makesSmartArt } from '../support/smart-art.mjs';

oneEditor('cell');

makesSmartArt({ begin: () => write('insert'), file });
