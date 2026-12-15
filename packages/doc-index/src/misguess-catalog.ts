import type { MisguessDocEntry } from './types.js';

/**
 * High-frequency LLM misguess auto-correction mappings covering:
 * - Flat DOM / GAS hallucinated shortcuts (`Shape.setText`, `Shape.getTextString`, `Shape.setFontSize`, `Shape.setFontColor`, `TableCell.setText`)
 * - `python-pptx` habits (`Slide.addShape`, `slide.shapes.add_textbox`, `slide.shapes.add_picture`, `slide.shapes.add_table`)
 * - HTML `<img>` habits (`Image.setUrl`, `Image.setSource`)
 * - Generic CRUD habits (`Shape.delete`, `Slide.deleteSlide`)
 * - Explicit save habits (`Presentation.save`, `Presentation.saveAndClose`)
 */
export const MISGUESS_CATALOG_ENTRIES: readonly MisguessDocEntry[] = [
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setText',
    aliases: [
      'shape.settext',
      'settext on shape',
      'PageElement.setText',
      'pageelement.settext',
      'shape.text',
    ],
    fix: 'call getText().setText() instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.getTextString',
    aliases: [
      'shape.gettextstring',
      'Shape.innerText',
      'shape.innertext',
      'Shape.textContent',
      'shape.textcontent',
      'TextRange.getText',
    ],
    fix: 'call shape.getText().asString() instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setFontSize',
    aliases: [
      'shape.setfontsize',
      'TextRange.setFontSize',
      'textrange.setfontsize',
      'TableCell.setFontSize',
    ],
    fix: 'call shape.getText().getTextStyle().setFontSize(pt) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setFontColor',
    aliases: [
      'shape.setfontcolor',
      'Shape.setTextColor',
      'shape.settextcolor',
      'TextRange.setFontColor',
      'TextRange.setColor',
      'TextStyle.setColor',
      'TextStyle.setFontColor',
    ],
    fix: 'call shape.getText().getTextStyle().setForegroundColor(hex) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setBold',
    aliases: ['shape.setbold', 'TextRange.setBold', 'textrange.setbold'],
    fix: 'call shape.getText().getTextStyle().setBold(true) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setBackgroundColor',
    aliases: [
      'shape.setbackgroundcolor',
      'Shape.setBackground',
      'TableCell.setBackgroundColor',
    ],
    fix: 'call shape.setFillColor(hex) or shape.getFill().setSolidFill(hex) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'TableCell.setText',
    aliases: ['tablecell.settext', 'cell.setText', 'cell.settext', 'cell.text'],
    fix: 'call cell.getText().setText(str) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Slide.addShape',
    aliases: [
      'slide.addshape',
      'slide.shapes.add_shape',
      'shapes.add_shape',
    ],
    fix: 'call slide.insertShape(shapeType, left, top, width, height) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'slide.shapes.add_textbox',
    aliases: [
      'Slide.addTextBox',
      'slide.addtextbox',
      'shapes.add_textbox',
      'add_textbox',
    ],
    fix: 'call slide.insertTextBox(text, left, top, width, height) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'slide.shapes.add_picture',
    aliases: [
      'Slide.addImage',
      'slide.addimage',
      'Slide.addPicture',
      'shapes.add_picture',
      'add_picture',
    ],
    fix: 'call slide.insertImage(sourceUri, left, top, width, height) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'slide.shapes.add_table',
    aliases: [
      'Slide.addTable',
      'slide.addtable',
      'shapes.add_table',
      'add_table',
    ],
    fix: 'call slide.insertTable(rows, columns, left, top, width, height) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Image.setUrl',
    aliases: ['image.seturl', 'Image.setSrc', 'image.setsrc', 'image.src'],
    fix: 'call image.replace(imageSource, crop?) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Image.setSource',
    aliases: ['image.setsource', 'Image.setImage', 'image.setimage', 'Image.setSourceUri'],
    fix: 'call image.replace(imageSource, crop?) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.delete',
    aliases: [
      'shape.delete',
      'PageElement.delete',
      'pageelement.delete',
      'element.delete',
      'Image.delete',
      'image.delete',
      'Table.delete',
      'table.delete',
      'Line.delete',
      'line.delete',
    ],
    fix: 'call element.remove() instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Slide.deleteSlide',
    aliases: [
      'slide.deleteslide',
      'Slide.delete',
      'slide.delete',
      'Presentation.deleteSlide',
      'presentation.deleteslide',
      'Presentation.removeSlide',
    ],
    fix: 'call slide.remove() instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Presentation.save',
    aliases: [
      'presentation.save',
      'prs.save',
      'SlidesApp.save',
      'slidesapp.save',
    ],
    fix: 'no-op needed: host commits, saves & readback-verifies automatically on script exit',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Presentation.saveAndClose',
    aliases: [
      'presentation.saveandclose',
      'SlidesApp.saveAndClose',
      'slidesapp.saveandclose',
    ],
    fix: 'no-op needed: host commits, saves & readback-verifies automatically on script exit',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'SlidesApp.openById',
    aliases: [
      'slidesapp.openbyid',
      'SlidesApp.openByUrl',
      'slidesapp.openbyurl',
    ],
    fix: 'call SlidesApp.getActivePresentation() instead; host binds target deck automatically',
  },
];
