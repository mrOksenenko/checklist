// Работа с PDF встроенными средствами macOS (PDFKit), без установки пакетов.
// osascript -l JavaScript pdf.js text <файл.pdf> <выход.txt>
// osascript -l JavaScript pdf.js png  <файл.pdf> <папка> <страницы через запятую>
ObjC.import('Quartz');
ObjC.import('AppKit');

function run(argv) {
  var mode = argv[0];
  var doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[1]));
  if (doc.isNil()) throw new Error('PDF не открывается: файл поврежден или это не PDF');
  if (doc.isLocked) throw new Error('PDF защищен паролем');
  var n = Number(doc.pageCount);

  if (mode === 'text') {
    var parts = [];
    for (var i = 0; i < n; i++) {
      var s = ObjC.unwrap(doc.pageAtIndex(i).string) || '';
      parts.push('===== СТРАНИЦА PDF ' + (i + 1) + ' =====\n' + s);
    }
    $(parts.join('\n\n')).writeToFileAtomicallyEncodingError(argv[2], true, $.NSUTF8StringEncoding, null);
    return String(n);
  }

  var done = [];
  argv[3].split(',').forEach(function (p) {
    var k = Number(p);
    if (k < 1 || k > n) return;
    var img = doc.pageAtIndex(k - 1).thumbnailOfSizeForBox($.NSMakeSize(1000, 1400), $.kPDFDisplayBoxMediaBox);
    var rep = $.NSBitmapImageRep.imageRepWithData(img.TIFFRepresentation);
    var png = rep.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $.NSDictionary.dictionary);
    var out = argv[2] + '/page-' + k + '.png';
    png.writeToFileAtomically(out, true);
    done.push(out);
  });
  return done.join('\n');
}
