// SmartArt on a slide.
import { oneEditor, openMenu } from '../support/app.mjs';
import { emptySlide, file } from '../support/menu-slide.mjs';
import { makesSmartArt } from '../support/smart-art.mjs';

oneEditor('slide');

makesSmartArt({ async begin() { await emptySlide(); await openMenu('insert'); }, file });
