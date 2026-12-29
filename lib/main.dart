import 'dart:html' as html;
import 'dart:math';
import 'dart:typed_data';

import 'package:excel/excel.dart';
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;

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
      List<String> loaded;
      if ((file.extension ?? '').toLowerCase() == 'xlsx') {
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
      final clean = Generator.clean(rawWords);
      if (clean.isEmpty)
        throw Exception('Please enter or load at least one valid word.');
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
      final blob = html.Blob([bytes], 'application/pdf');
      final url = html.Url.createObjectUrlFromBlob(blob);
      html.AnchorElement(href: url)
        ..setAttribute(
          'download',
          '${title.text.trim().replaceAll(RegExp(r'[^A-Za-z0-9_-]+'), '_')}.pdf',
        )
        ..click();
      html.Url.revokeObjectUrl(url);
      setState(
        () => status = 'Created PDF workbook with ${puzzles.length} puzzles',
      );
    } catch (e) {
      setState(() => status = 'Generation failed: $e');
    }
  }

  Future<Uint8List> buildPdf(List<Puzzle> puzzles) async {
    final doc = pw.Document();
    pw.Widget grid(Puzzle p, {bool answer = false}) => pw.Table(
      children: p.grid
          .asMap()
          .entries
          .map(
            (row) => pw.TableRow(
              children: row.value.asMap().entries.map((cell) {
                final marked =
                    answer &&
                    p.placements.values.any(
                      (x) => x.cells.contains(Point(row.key, cell.key)),
                    );
                return pw.Container(
                  width: 27,
                  height: 27,
                  alignment: pw.Alignment.center,
                  decoration: pw.BoxDecoration(
                    border: pw.Border.all(width: .35),
                    color: marked ? PdfColors.grey300 : null,
                  ),
                  child: pw.Text(
                    cell.value,
                    style: pw.TextStyle(
                      fontSize: 10,
                      color: marked ? PdfColors.red : PdfColors.black,
                      fontWeight: pw.FontWeight.bold,
                    ),
                  ),
                );
              }).toList(),
            ),
          )
          .toList(),
    );
    pw.Widget list(Puzzle p) => pw.Wrap(
      spacing: 22,
      runSpacing: 5,
      children: p.words
          .map((w) => pw.SizedBox(width: 140, child: pw.Text(w)))
          .toList(),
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

  @override
  Widget build(BuildContext context) => MaterialApp(
    debugShowCheckedModeBanner: false,
    title: 'Word Search Workbook Pro',
    theme: ThemeData(
      colorScheme: ColorScheme.fromSeed(seedColor: Colors.indigo),
      useMaterial3: true,
    ),
    home: Scaffold(
      appBar: AppBar(title: const Text('Word Search Workbook Pro')),
      body: Center(
        child: ConstrainedBox(
          constraints: const BoxConstraints(maxWidth: 1050),
          child: Padding(
            padding: const EdgeInsets.all(24),
            child: ListView(
              children: [
                TextField(
                  controller: title,
                  decoration: const InputDecoration(
                    labelText: 'Workbook title',
                  ),
                ),
                const SizedBox(height: 14),
                Wrap(
                  spacing: 18,
                  runSpacing: 10,
                  children: [
                    DropdownButton<int>(
                      value: size,
                      items: [
                        for (var n = 8; n <= 30; n++)
                          DropdownMenuItem(
                            value: n,
                            child: Text('Grid size: $n'),
                          ),
                      ],
                      onChanged: (v) => setState(() => size = v!),
                    ),
                    DropdownButton<int>(
                      value: perPuzzle,
                      items: [
                        for (var n = 5; n <= 40; n++)
                          DropdownMenuItem(
                            value: n,
                            child: Text('Words per puzzle: $n'),
                          ),
                      ],
                      onChanged: (v) => setState(() => perPuzzle = v!),
                    ),
                    FilterChip(
                      label: const Text('Allow backwards'),
                      selected: backwards,
                      onSelected: (v) => setState(() => backwards = v),
                    ),
                    FilterChip(
                      label: const Text('Allow diagonals'),
                      selected: diagonal,
                      onSelected: (v) => setState(() => diagonal = v),
                    ),
                    FilterChip(
                      label: const Text('Teacher answer keys'),
                      selected: teacher,
                      onSelected: (v) => setState(() => teacher = v),
                    ),
                  ],
                ),
                const SizedBox(height: 16),
                Wrap(
                  spacing: 12,
                  children: [
                    FilledButton.icon(
                      onPressed: loadList,
                      icon: const Icon(Icons.upload_file),
                      label: const Text('Load TXT/CSV/XLSX'),
                    ),
                    OutlinedButton.icon(
                      onPressed: () => words.clear(),
                      icon: const Icon(Icons.clear),
                      label: const Text('Clear words'),
                    ),
                    FilledButton.icon(
                      onPressed: generate,
                      icon: const Icon(Icons.picture_as_pdf),
                      label: const Text('Generate PDF workbook'),
                    ),
                  ],
                ),
                const SizedBox(height: 16),
                TextField(
                  controller: words,
                  minLines: 14,
                  maxLines: 24,
                  decoration: const InputDecoration(
                    border: OutlineInputBorder(),
                    labelText: 'Words (one per line or comma separated)',
                    alignLabelWithHint: true,
                  ),
                ),
                const SizedBox(height: 10),
                Text(status, style: Theme.of(context).textTheme.bodySmall),
              ],
            ),
          ),
        ),
      ),
    ),
  );
}
