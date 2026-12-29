import 'dart:js_interop';
import 'dart:math';
import 'dart:typed_data';

import 'package:excel/excel.dart' hide Border;
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;
import 'package:web/web.dart' as web;

void main() => runApp(const WordSearchApp());

class Placement {
  Placement(this.word, this.cells);
  final String word;
  final List<Point<int>> cells;
}

class Puzzle {
  Puzzle(this.title, this.grid, this.words, this.placements);
  final String title;
  final List<List<String>> grid;
  final List<String> words;
  final Map<String, Placement> placements;
}

class Generator {
  Generator({
    required this.size,
    required this.backwards,
    required this.diagonal,
  }) : random = Random();
  final int size;
  final bool backwards, diagonal;
  final Random random;
  List<List<int>> get directions {
    final d = <List<int>>[
      [0, 1],
      [1, 0],
    ];
    if (diagonal)
      d.addAll([
        [1, 1],
        [1, -1],
      ]);
    if (backwards) {
      d.addAll([
        [0, -1],
        [-1, 0],
      ]);
      if (diagonal)
        d.addAll([
          [-1, -1],
          [-1, 1],
        ]);
    }
    return d;
  }

  static List<String> clean(Iterable<String> input) {
    final seen = <String>{};
    final out = <String>[];
    for (final raw in input) {
      final w = raw.replaceAll(RegExp(r'[^A-Za-z]'), '').toUpperCase();
      if (w.length >= 2 && seen.add(w)) out.add(w);
    }
    return out;
  }

  Puzzle generate(Iterable<String> input, String title) {
    final words = clean(input).where((w) => w.length <= size).toList()
      ..sort((a, b) => b.length.compareTo(a.length));
    if (words.isEmpty) throw Exception('No words fit in a $size x $size grid.');
    final grid = List.generate(size, (_) => List.filled(size, ''));
    final placements = <String, Placement>{};
    for (final word in words) {
      ({int r, int c, int dr, int dc, int overlap})? best;
      for (var a = 0; a < 750; a++) {
        final dir = directions[random.nextInt(directions.length)];
        final r = random.nextInt(size), c = random.nextInt(size);
        var ok = true, overlap = 0;
        for (var i = 0; i < word.length; i++) {
          final rr = r + dir[0] * i, cc = c + dir[1] * i;
          if (rr < 0 ||
              cc < 0 ||
              rr >= size ||
              cc >= size ||
              (grid[rr][cc].isNotEmpty && grid[rr][cc] != word[i])) {
            ok = false;
            break;
          }
          if (grid[rr][cc] == word[i]) overlap++;
        }
        if (ok && (best == null || overlap > best.overlap))
          best = (r: r, c: c, dr: dir[0], dc: dir[1], overlap: overlap);
      }
      if (best != null) {
        final cells = <Point<int>>[];
        for (var i = 0; i < word.length; i++) {
          final rr = best.r + best.dr * i, cc = best.c + best.dc * i;
          grid[rr][cc] = word[i];
          cells.add(Point(rr, cc));
        }
        placements[word] = Placement(word, cells);
      }
    }
    const letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    for (var r = 0; r < size; r++) {
      for (var c = 0; c < size; c++) {
        if (grid[r][c].isEmpty)
          grid[r][c] = letters[random.nextInt(letters.length)];
      }
    }
    return Puzzle(title, grid, placements.keys.toList(), placements);
  }
}

class WordSearchApp extends StatefulWidget {
  const WordSearchApp({super.key});
  @override
  State<WordSearchApp> createState() => _WordSearchState();
}

class _WordSearchState extends State<WordSearchApp> {
  static const maxUploadBytes = 10 * 1024 * 1024;
  static const maxInputCharacters = 200000;
  static const maxWordsPerWorkbook = 500;
  final title = TextEditingController(text: 'Word Search Workbook');
  final words = TextEditingController(
    text: 'APPLE\nBANANA\nORANGE\nGRAPE\nPEAR\nTIGER\nLION\nELEPHANT\nZEBRA\nPYTHON\nPUZZLE\nWORKBOOK\nSCHOOL\nTEACHER\nSTUDENT\nMATHS\nSCIENCE\nHISTORY\nREADING\nWRITING',
  );
  int size = 15, perPuzzle = 15;
  bool backwards = true, diagonal = true, teacher = true;
  String status = 'Ready';
  List<String> get rawWords => words.text
      .replaceAll(',', '\n')
      .split('\n')
      .map((e) => e.trim())
      .where((e) => e.isNotEmpty)
      .toList();
  Future<void> loadList() async {
    final result = await FilePicker.platform.pickFiles(
      withData: true,
      type: FileType.custom,
      allowedExtensions: ['txt', 'csv', 'xlsx'],
    );
    if (result == null || result.files.single.bytes == null) return;
    final file = result.files.single;
    try {
      if (file.bytes!.length > maxUploadBytes) {
        throw Exception('That file is larger than the 10 MB upload limit.');
      }
      final extension = (file.extension ?? '').toLowerCase();
      if (!const {'txt', 'csv', 'xlsx'}.contains(extension)) {
        throw Exception('Only TXT, CSV, and XLSX files are supported.');
      }
      List<String> loaded;
      if (extension == 'xlsx') {
        final book = Excel.decodeBytes(file.bytes!);
        loaded = [];
        for (final sheet in book.tables.values) {
          for (final row in sheet.rows) {
            for (final cell in row) {
              if (cell?.value != null) loaded.add(cell!.value.toString());
            }
          }
        }
      } else {
        loaded = String.fromCharCodes(file.bytes!)
            .replaceFirst('\uFEFF', '')
            .split(RegExp(r'[,\r\n]+'))
            .where((e) => e.trim().isNotEmpty && !e.trim().startsWith('#'))
            .toList();
      }
      setState(() {
        words.text = loaded.join('\n');
        status = 'Loaded ${loaded.length} words from ${file.name}';
      });
    } catch (e) {
      setState(() => status = 'Load failed: $e');
    }
  }

  Future<void> generate() async {
    try {
      if (words.text.length > maxInputCharacters) {
        throw Exception('The word list is limited to 200,000 characters.');
      }
      final clean = Generator.clean(rawWords);
      if (clean.isEmpty)
        throw Exception('Please enter or load at least one valid word.');
      if (clean.length > maxWordsPerWorkbook) {
        throw Exception('A workbook is limited to 500 words.');
      }
      final gen = Generator(
        size: size,
        backwards: backwards,
        diagonal: diagonal,
      );
      final puzzles = <Puzzle>[];
      for (var i = 0; i < clean.length; i += perPuzzle)
        puzzles.add(
          gen.generate(
            clean.sublist(i, min(i + perPuzzle, clean.length)),
            'Puzzle ${puzzles.length + 1}',
          ),
        );
      final bytes = await buildPdf(puzzles);
      final blob = web.Blob(
        <JSAny>[bytes.toJS].toJS,
        web.BlobPropertyBag(type: 'application/pdf'),
      );
      final url = web.URL.createObjectURL(blob);
      var safeTitle = title.text
          .trim()
          .replaceAll(RegExp(r'[^A-Za-z0-9_-]+'), '_')
          .replaceAll(RegExp(r'_+'), '_')
          .replaceAll(RegExp(r'^[_-]+|[_-]+$'), '');
      if (safeTitle.length > 80) safeTitle = safeTitle.substring(0, 80);
      final anchor = web.HTMLAnchorElement()
        ..href = url
        ..download =
            '${safeTitle.isEmpty ? 'word_search_workbook' : safeTitle}.pdf';
      anchor.click();
      // Browser downloads begin asynchronously. Revoking the object URL
      // immediately can leave an otherwise valid PDF empty in some browsers.
      Future<void>.delayed(
        const Duration(seconds: 2),
        () => web.URL.revokeObjectURL(url),
      );
      setState(
        () => status = 'Created PDF workbook with ${puzzles.length} puzzles',
      );
    } catch (e) {
      setState(() => status = 'Generation failed: $e');
    }
  }

  Future<Uint8List> buildPdf(List<Puzzle> puzzles) async {
    final doc = pw.Document();
    pw.Widget grid(Puzzle p, {bool answer = false}) => pw.Column(
      mainAxisSize: pw.MainAxisSize.min,
      children: p.grid.asMap().entries.map((row) {
        final cellSize = min(27.0, 450.0 / p.grid.length);
        final fontSize = max(5.0, min(10.0, cellSize * .38));
        return pw.Row(
          mainAxisSize: pw.MainAxisSize.min,
          children: row.value.asMap().entries.map((cell) {
            final marked =
                answer &&
                p.placements.values.any(
                  (x) => x.cells.contains(Point(row.key, cell.key)),
                );
            return pw.Container(
              width: cellSize,
              height: cellSize,
              alignment: pw.Alignment.center,
              decoration: pw.BoxDecoration(
                border: pw.Border.all(width: .35),
                color: marked ? PdfColors.grey300 : PdfColors.white,
              ),
              child: pw.Text(
                cell.value,
                style: pw.TextStyle(
                  fontSize: fontSize,
                  color: marked ? PdfColors.red : PdfColors.black,
                  fontWeight: pw.FontWeight.bold,
                ),
              ),
            );
          }).toList(),
        );
      }).toList(),
    );
    pw.Widget list(Puzzle p) => pw.Wrap(
      spacing: 22,
      runSpacing: 7,
      children: p.words.map((w) => pw.Text(w)).toList(),
    );
    doc.addPage(
      pw.Page(
        build: (_) => pw.Center(
          child: pw.Column(
            mainAxisAlignment: pw.MainAxisAlignment.center,
            children: [
              pw.Text(title.text, style: pw.TextStyle(fontSize: 26)),
              pw.SizedBox(height: 20),
              pw.Text('Printable workbook edition'),
            ],
          ),
        ),
      ),
    );
    doc.addPage(
      pw.Page(
        build: (c) => pw.Column(
          crossAxisAlignment: pw.CrossAxisAlignment.start,
          children: [
            pw.Text('Table of Contents', style: pw.Theme.of(c).header1),
            ...puzzles.asMap().entries.map(
              (e) => pw.Text('Puzzle ${e.key + 1}: ${e.value.title}'),
            ),
            if (teacher) pw.Text('Answer keys are included after the puzzles.'),
          ],
        ),
      ),
    );
    for (final p in puzzles)
      doc.addPage(
        pw.Page(
          build: (c) => pw.Column(
            crossAxisAlignment: pw.CrossAxisAlignment.start,
            children: [
              pw.Text(p.title, style: pw.Theme.of(c).header1),
              grid(p),
              pw.SizedBox(height: 16),
              pw.Text('Word List', style: pw.Theme.of(c).header2),
              list(p),
            ],
          ),
        ),
      );
    if (teacher) {
      doc.addPage(
        pw.Page(
          build: (_) => pw.Center(
            child: pw.Text('Answer Key', style: pw.TextStyle(fontSize: 26)),
          ),
        ),
      );
      for (final p in puzzles)
        doc.addPage(
          pw.Page(
            build: (c) => pw.Column(
              crossAxisAlignment: pw.CrossAxisAlignment.start,
              children: [
                pw.Text(
                  'Answer Key: ${p.title}',
                  style: pw.Theme.of(c).header1,
                ),
                grid(p, answer: true),
                pw.SizedBox(height: 16),
                list(p),
              ],
            ),
          ),
        );
    }
    return doc.save();
  }

  Widget _card({
    required Widget child,
    EdgeInsets padding = const EdgeInsets.all(22),
  }) => Container(
    padding: padding,
    decoration: BoxDecoration(
      color: Colors.white.withValues(alpha: .92),
      borderRadius: BorderRadius.circular(28),
      border: Border.all(color: const Color(0xFFE7E2FF)),
      boxShadow: const [
        BoxShadow(
          color: Color(0x120B0830),
          blurRadius: 24,
          offset: Offset(0, 10),
        ),
      ],
    ),
    child: child,
  );

  Widget _toggle(
    String label,
    bool value,
    ValueChanged<bool> onChanged,
    IconData icon,
  ) => FilterChip(
    avatar: Icon(icon, size: 17),
    label: Text(label),
    selected: value,
    onSelected: onChanged,
    showCheckmark: false,
    padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 10),
  );

  @override
  Widget build(BuildContext context) => MaterialApp(
    debugShowCheckedModeBanner: false,
    title: 'Word Search Workbook Pro',
    theme: ThemeData(
      useMaterial3: true,
      fontFamily: 'Arial',
      scaffoldBackgroundColor: const Color(0xFFF7F5FF),
      colorScheme: ColorScheme.fromSeed(
        seedColor: const Color(0xFF635BFF),
        brightness: Brightness.light,
      ),
      inputDecorationTheme: InputDecorationTheme(
        filled: true,
        fillColor: const Color(0xFFFBFAFF),
        border: OutlineInputBorder(
          borderRadius: BorderRadius.circular(18),
          borderSide: const BorderSide(color: Color(0xFFE7E2FF)),
        ),
        enabledBorder: OutlineInputBorder(
          borderRadius: BorderRadius.circular(18),
          borderSide: const BorderSide(color: Color(0xFFE7E2FF)),
        ),
        focusedBorder: OutlineInputBorder(
          borderRadius: BorderRadius.circular(18),
          borderSide: const BorderSide(color: Color(0xFF635BFF), width: 2),
        ),
      ),
    ),
    home: Scaffold(
      body: Stack(
        children: [
          Positioned(
            top: -100,
            right: -70,
            child: Container(
              width: 300,
              height: 300,
              decoration: const BoxDecoration(
                shape: BoxShape.circle,
                color: Color(0x22FFB84D),
              ),
            ),
          ),
          Positioned(
            bottom: -130,
            left: -100,
            child: Container(
              width: 360,
              height: 360,
              decoration: const BoxDecoration(
                shape: BoxShape.circle,
                color: Color(0x22635BFF),
              ),
            ),
          ),
          SafeArea(
            child: Center(
              child: ConstrainedBox(
                constraints: const BoxConstraints(maxWidth: 1180),
                child: Padding(
                  padding: const EdgeInsets.fromLTRB(24, 28, 24, 32),
                  child: LayoutBuilder(
                    builder: (context, constraints) {
                      final wide = constraints.maxWidth > 900;
                      final intro = Row(
                        crossAxisAlignment: CrossAxisAlignment.start,
                        children: [
                          Container(
                            width: 58,
                            height: 58,
                            decoration: BoxDecoration(
                              color: const Color(0xFF17142F),
                              borderRadius: BorderRadius.circular(18),
                            ),
                            child: const Icon(
                              Icons.auto_awesome,
                              color: Color(0xFFFFC857),
                              size: 30,
                            ),
                          ),
                          const SizedBox(width: 16),
                          const Expanded(
                            child: Column(
                              crossAxisAlignment: CrossAxisAlignment.start,
                              children: [
                                Text(
                                  'WORD SEARCH LAB',
                                  style: TextStyle(
                                    fontSize: 13,
                                    fontWeight: FontWeight.w800,
                                    letterSpacing: 2.2,
                                    color: Color(0xFF635BFF),
                                  ),
                                ),
                                SizedBox(height: 4),
                                Text(
                                  'Make puzzles. Stir brains.',
                                  style: TextStyle(
                                    fontSize: 34,
                                    fontWeight: FontWeight.w900,
                                    color: Color(0xFF17142F),
                                    height: 1.05,
                                  ),
                                ),
                                SizedBox(height: 7),
                                Text(
                                  'A playful workbook generator for curious minds and professional puzzle gremlins.',
                                  style: TextStyle(
                                    fontSize: 15,
                                    color: Color(0xFF65617A),
                                  ),
                                ),
                              ],
                            ),
                          ),
                        ],
                      );
                      final settings = _card(
                        child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            const Text(
                              '01  SET THE VIBE',
                              style: TextStyle(
                                fontSize: 12,
                                fontWeight: FontWeight.w900,
                                letterSpacing: 1.4,
                                color: Color(0xFF635BFF),
                              ),
                            ),
                            const SizedBox(height: 16),
                            TextField(
                              controller: title,
                              decoration: const InputDecoration(
                                labelText: 'Workbook title',
                                prefixIcon: Icon(Icons.title),
                              ),
                            ),
                            const SizedBox(height: 16),
                            Wrap(
                              spacing: 10,
                              runSpacing: 10,
                              children: [
                                DropdownButtonFormField<int>(
                                  value: size,
                                  decoration: const InputDecoration(
                                    labelText: 'Grid size',
                                    prefixIcon: Icon(Icons.grid_4x4),
                                  ),
                                  items: [
                                    for (var n = 8; n <= 30; n++)
                                      DropdownMenuItem(
                                        value: n,
                                        child: Text('$n × $n'),
                                      ),
                                  ],
                                  onChanged: (v) => setState(() => size = v!),
                                ),
                                DropdownButtonFormField<int>(
                                  value: perPuzzle,
                                  decoration: const InputDecoration(
                                    labelText: 'Words per puzzle',
                                    prefixIcon: Icon(
                                      Icons.format_list_numbered,
                                    ),
                                  ),
                                  items: [
                                    for (var n = 5; n <= 40; n++)
                                      DropdownMenuItem(
                                        value: n,
                                        child: Text('$n words'),
                                      ),
                                  ],
                                  onChanged: (v) =>
                                      setState(() => perPuzzle = v!),
                                ),
                              ],
                            ),
                            const SizedBox(height: 16),
                            const Text(
                              'Puzzle physics',
                              style: TextStyle(
                                fontWeight: FontWeight.w800,
                                color: Color(0xFF17142F),
                              ),
                            ),
                            const SizedBox(height: 9),
                            Wrap(
                              spacing: 8,
                              runSpacing: 8,
                              children: [
                                _toggle(
                                  'Backwards',
                                  backwards,
                                  (v) => setState(() => backwards = v),
                                  Icons.sync_alt,
                                ),
                                _toggle(
                                  'Diagonals',
                                  diagonal,
                                  (v) => setState(() => diagonal = v),
                                  Icons.call_made,
                                ),
                                _toggle(
                                  'Answer keys',
                                  teacher,
                                  (v) => setState(() => teacher = v),
                                  Icons.school,
                                ),
                              ],
                            ),
                          ],
                        ),
                      );
                      final wordEditor = _card(
                        child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            Row(
                              children: [
                                const Expanded(
                                  child: Text(
                                    '02  LOAD YOUR WORDS',
                                    style: TextStyle(
                                      fontSize: 12,
                                      fontWeight: FontWeight.w900,
                                      letterSpacing: 1.4,
                                      color: Color(0xFF635BFF),
                                    ),
                                  ),
                                ),
                                const Text(
                                  'one per line or comma-separated',
                                  style: TextStyle(
                                    fontSize: 12,
                                    color: Color(0xFF8A86A1),
                                  ),
                                ),
                              ],
                            ),
                            const SizedBox(height: 16),
                            TextField(
                              controller: words,
                              minLines: wide ? 18 : 12,
                              maxLines: wide ? 22 : 18,
                              decoration: const InputDecoration(
                                hintText: 'TYPE YOUR WORDS HERE…',
                                alignLabelWithHint: true,
                              ),
                            ),
                            const SizedBox(height: 14),
                            Wrap(
                              spacing: 10,
                              runSpacing: 10,
                              children: [
                                FilledButton.icon(
                                  onPressed: loadList,
                                  icon: const Icon(Icons.upload_file),
                                  label: const Text('Import list'),
                                ),
                                OutlinedButton.icon(
                                  onPressed: () => words.clear(),
                                  icon: const Icon(Icons.close),
                                  label: const Text('Clear'),
                                ),
                              ],
                            ),
                          ],
                        ),
                      );
                      final action = _card(
                        padding: const EdgeInsets.symmetric(
                          horizontal: 22,
                          vertical: 18,
                        ),
                        child: Row(
                          children: [
                            Container(
                              width: 42,
                              height: 42,
                              decoration: BoxDecoration(
                                color: const Color(0xFFFFC857),
                                borderRadius: BorderRadius.circular(13),
                              ),
                              child: const Icon(
                                Icons.bolt,
                                color: Color(0xFF17142F),
                              ),
                            ),
                            const SizedBox(width: 13),
                            Expanded(
                              child: Column(
                                crossAxisAlignment: CrossAxisAlignment.start,
                                children: [
                                  const Text(
                                    'Ready to make some brain candy?',
                                    style: TextStyle(
                                      fontWeight: FontWeight.w900,
                                      color: Color(0xFF17142F),
                                    ),
                                  ),
                                  Text(
                                    status,
                                    style: const TextStyle(
                                      fontSize: 12,
                                      color: Color(0xFF716C86),
                                    ),
                                  ),
                                ],
                              ),
                            ),
                            FilledButton.icon(
                              onPressed: generate,
                              icon: const Icon(Icons.picture_as_pdf),
                              label: const Text('Generate PDF'),
                            ),
                          ],
                        ),
                      );
                      return ListView(
                        children: [
                          intro,
                          const SizedBox(height: 28),
                          if (wide)
                            Row(
                              crossAxisAlignment: CrossAxisAlignment.start,
                              children: [
                                Expanded(child: settings),
                                const SizedBox(width: 18),
                                Expanded(child: wordEditor),
                              ],
                            )
                          else ...[
                            settings,
                            const SizedBox(height: 18),
                            wordEditor,
                          ],
                          const SizedBox(height: 18),
                          action,
                          const SizedBox(height: 18),
                          const Center(
                            child: Text(
                              'BUILT FOR BIG IDEAS • NO BACKEND • YOUR WORDS STAY LOCAL',
                              style: TextStyle(
                                fontSize: 10,
                                fontWeight: FontWeight.w800,
                                letterSpacing: 1.2,
                                color: Color(0xFF9B96B2),
                              ),
                            ),
                          ),
                        ],
                      );
                    },
                  ),
                ),
              ),
            ),
          ),
        ],
      ),
    ),
  );
}
