// The group "styles" of the menu "home" of a document.
import { t } from '../../strings.js';
import { toast } from '../../ui.js';

/** What a style is called here. Those that a person has made keep their names. */
export function styleName(name) {
  const level = /^heading ([1-9])$/i.exec(name)?.[1];
  if (level) return t('style.heading', { level });
  const line = /^toc ([1-9])$/i.exec(name)?.[1];
  if (line) return t('style.contents', { level: line });
  switch (name.toLowerCase()) {
    case 'normal': return t('style.normal');
    case 'title': return t('style.title');
    case 'subtitle': return t('style.subtitle');
    case 'no spacing': return t('style.noSpacing');
    case 'quote': return t('style.quote');
    case 'intense quote': return t('style.intenseQuote');
    case 'list paragraph': return t('style.list');
    case 'caption': return t('style.caption');
    case 'toc heading': return t('style.contentsHeading');
    case 'table of figures': return t('style.figures');
    case 'footnote text': return t('style.footnote');
    case 'endnote text': return t('style.endnote');
    case 'header': return t('style.header');
    case 'footer': return t('style.footer');
    default: return name;
  }
}

export function stylesGroup(engine) {
  const { api } = engine;
  const own = (now) => engine.styles().find((style) => style.name === now.style)?.own;
  let name = '';
  return {
    id: 'styles',
    parts: [
      {
        id: 'style', value: (now) => (now.style ? styleName(now.style) : t('part.mixed')),
        list: () => engine.styles().map((style) => ({ id: `style-${style.name}`, name: styleName(style.name), look: style, isOn: (now) => now.style === style.name, run: () => api.put_Style(style.name) })),
      },
      {
        id: 'styleNew',
        page: () => [
          { id: 'styleName', field: 'text', value: () => name, set: (text) => { name = text.trim(); } },
          {
            id: 'styleMake', icon: 'plus', closes: true, isOff: () => !name, hint: 'hint.styleName',
            run() {
              const style = api.asc_GetStyleFromFormatting();
              style.put_Name(name);
              api.asc_AddNewStyle(style);
              toast(t('styleMade', { name }));
              name = '';
            },
          },
        ],
      },
      {
        id: 'styleUpdate', icon: 'refresh', isOff: (now) => !now.style, hint: 'hint.oneStyle',
        run(now) {
          const style = api.asc_GetStyleFromFormatting();
          style.put_Name(now.style);
          api.asc_AddNewStyle(style);
          toast(t('styleChanged', { name: styleName(now.style) }));
        },
      },
      { id: 'styleDelete', icon: 'trash', isOff: (now) => !own(now), hint: 'hint.ownStyle', run: (now) => api.asc_RemoveStyle(now.style) },
    ],
  };
}
