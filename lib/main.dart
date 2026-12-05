// سامانه درصد محصولات
import 'dart:async';
import 'dart:convert';
import 'dart:io';
import 'dart:typed_data';

import 'package:excel/excel.dart' as xl;
import 'package:file_picker/file_picker.dart';
import 'package:fl_chart/fl_chart.dart';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:image_picker/image_picker.dart';
import 'package:local_auth/local_auth.dart';
import 'package:open_filex/open_filex.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;
import 'package:path_provider/path_provider.dart';
import 'package:share_plus/share_plus.dart';
import 'package:shared_preferences/shared_preferences.dart';

// ───────────────────────── رنگ‌ها ─────────────────────────
const kDeep = Color(0xFF0B4F4A);
const kTeal = Color(0xFF0F766E);
const kBg = Color(0xFFF3F5F4);
const kInk = Color(0xFF14262B);
const kLine = Color(0xFFDCE3DF);
const kMuted = Color(0xFF4A5A5E);
const kRed = Color(0xFFB3261E);
const kGreen = Color(0xFF1B6E3C);

// هر محصول یک رنگ: [تیره، اصلی، روشن]
const kPal = <List<Color>>[
  [Color(0xFF8E1B1B), Color(0xFFD32F2F), Color(0xFFFF8A80)],
  [Color(0xFF0D3B73), Color(0xFF1976D2), Color(0xFF7FB5F0)],
  [Color(0xFF7A3F00), Color(0xFFC26A00), Color(0xFFFFC266)],
  [Color(0xFF3F1D6B), Color(0xFF7B3FBF), Color(0xFFC6A0F0)],
  [Color(0xFF0B4F4A), Color(0xFF14A39A), Color(0xFF7FE0D8)],
  [Color(0xFF1B5E20), Color(0xFF43A047), Color(0xFFA5E08A)],
  [Color(0xFF6B0A3A), Color(0xFFC2185B), Color(0xFFF48FB1)],
  [Color(0xFF3E2723), Color(0xFF8D6E63), Color(0xFFD7CCC8)],
];
List<Color> palOf(int i) => kPal[i % kPal.length];

// ───────────────────────── تقویم شمسی ─────────────────────────
int _div(int a, int b) => a ~/ b;
int _mod(int a, int b) => a - (a ~/ b) * b;

const _br = [-61, 9, 38, 199, 426, 686, 756, 818, 1111, 1181, 1210, 1635, 2060, 2097, 2192, 2262, 2324, 2394, 2456, 3178];

class _JC {
  final int leap, gy, march;
  _JC(this.leap, this.gy, this.march);
}

_JC _jalCal(int jy) {
  final gy = jy + 621;
  var leapJ = -14;
  var jp = _br[0];
  var jump = 0;
  for (var i = 1; i < _br.length; i++) {
    final jm = _br[i];
    jump = jm - jp;
    if (jy < jm) break;
    leapJ += _div(jump, 33) * 8 + _div(_mod(jump, 33), 4);
    jp = jm;
  }
  var n = jy - jp;
  leapJ += _div(n, 33) * 8 + _div(_mod(n, 33) + 3, 4);
  if (_mod(jump, 33) == 4 && jump - n == 4) leapJ += 1;
  final leapG = _div(gy, 4) - _div((_div(gy, 100) + 1) * 3, 4) - 150;
  final march = 20 + leapJ - leapG;
  if (jump - n < 6) n = n - jump + _div(jump + 4, 33) * 33;
  var leap = _mod(_mod(n + 1, 33) - 1, 4);
  if (leap == -1) leap = 4;
  return _JC(leap, gy, march);
}

int _g2d(int gy, int gm, int gd) {
  var d = _div((gy + _div(gm - 8, 6) + 100100) * 1461, 4) + _div(153 * _mod(gm + 9, 12) + 2, 5) + gd - 34840408;
  d = d - _div(_div(gy + 100100 + _div(gm - 8, 6), 100) * 3, 4) + 752;
  return d;
}

List<int> _d2g(int jdn) {
  var j = 4 * jdn + 139361631;
  j = j + _div(_div(4 * jdn + 183187720, 146097) * 3, 4) * 4 - 3908;
  final i = _div(_mod(j, 1461), 4) * 5 + 308;
  final gd = _div(_mod(i, 153), 5) + 1;
  final gm = _mod(_div(i, 153), 12) + 1;
  final gy = _div(j, 1461) - 100100 + _div(8 - gm, 6);
  return [gy, gm, gd];
}

int _j2d(int jy, int jm, int jd) {
  final r = _jalCal(jy);
  return _g2d(r.gy, 3, r.march) + (jm - 1) * 31 - _div(jm, 7) * (jm - 7) + jd - 1;
}

List<int> _d2j(int jdn) {
  final gy = _d2g(jdn)[0];
  var jy = gy - 621;
  final r = _jalCal(jy);
  final jdn1f = _g2d(gy, 3, r.march);
  var k = jdn - jdn1f;
  if (k >= 0) {
    if (k <= 185) return [jy, 1 + _div(k, 31), _mod(k, 31) + 1];
    k -= 186;
  } else {
    jy -= 1;
    k += 179;
    if (r.leap == 1) k += 1;
  }
  return [jy, 7 + _div(k, 30), _mod(k, 30) + 1];
}

/// [سال، ماه، روز] شمسی
List<int> toJ(DateTime d) => _d2j(_g2d(d.year, d.month, d.day));

DateTime fromJ(int y, int m, int d, [int h = 0, int mi = 0]) {
  final g = _d2g(_j2d(y, m, d));
  return DateTime(g[0], g[1], g[2], h, mi);
}

int monthLen(int y, int m) => m <= 6 ? 31 : (m <= 11 ? 30 : (_jalCal(y).leap == 0 ? 30 : 29));

const kMonths = ['فروردین', 'اردیبهشت', 'خرداد', 'تیر', 'مرداد', 'شهریور', 'مهر', 'آبان', 'آذر', 'دی', 'بهمن', 'اسفند'];

String fa(Object s) => s.toString().replaceAllMapped(RegExp(r'[0-9]'), (m) => '۰۱۲۳۴۵۶۷۸۹'[int.parse(m[0]!)]);

String lat(String s) {
  const p = '۰۱۲۳۴۵۶۷۸۹';
  const a = '٠١٢٣٤٥٦٧٨٩';
  final b = StringBuffer();
  for (final r in s.runes) {
    final ch = String.fromCharCode(r);
    final i = p.indexOf(ch);
    final k = a.indexOf(ch);
    if (i >= 0) {
      b.write(i);
    } else if (k >= 0) {
      b.write(k);
    } else {
      b.write(ch);
    }
  }
  return b.toString();
}

String jFull(DateTime d) {
  final j = toJ(d);
  return fa('${j[2]} ${kMonths[j[1] - 1]} ${j[0]}');
}

String jNum(DateTime d) {
  final j = toJ(d);
  return fa('${j[0]}/${j[1].toString().padLeft(2, '0')}/${j[2].toString().padLeft(2, '0')}');
}

String hm(DateTime d) => fa('${d.hour.toString().padLeft(2, '0')}:${d.minute.toString().padLeft(2, '0')}');

String iso(DateTime d) => '${d.year.toString().padLeft(4, '0')}-${d.month.toString().padLeft(2, '0')}-${d.day.toString().padLeft(2, '0')}';

String fmtN(double v) {
  final s = v.toStringAsFixed(1);
  return fa(s.endsWith('.0') ? s.substring(0, s.length - 2) : s);
}

double? parseNum(String t) {
  final s = lat(t.trim()).replaceAll('٫', '.').replaceAll(',', '.').replaceAll('،', '.');
  if (s.isEmpty) return null;
  return double.tryParse(s);
}

// ───────────────────────── مدل‌ها ─────────────────────────
class Store {
  String name, agent, code, date;
  Map<String, double?> v; // null یا ۰ = محصول موجود نبود
  Store({this.name = '', this.agent = '', this.code = '', required this.date, required this.v});

  Map<String, dynamic> toJson() => {'name': name, 'agent': agent, 'code': code, 'date': date, 'v': v};

  factory Store.fromJson(Map<String, dynamic> j) => Store(
        name: (j['name'] ?? '') as String,
        agent: (j['agent'] ?? '') as String,
        code: (j['code'] ?? '') as String,
        date: j['date'] as String,
        v: ((j['v'] ?? {}) as Map).map((k, x) => MapEntry(k as String, (x as num?)?.toDouble())),
      );
}

class FormData {
  String id, city, start;
  String? end;
  bool closed;
  List<Store> stores;
  FormData({required this.id, required this.city, required this.start, this.end, this.closed = false, List<Store>? stores})
      : stores = stores ?? [];

  Map<String, dynamic> toJson() => {
        'id': id,
        'city': city,
        'start': start,
        'end': end,
        'closed': closed,
        'stores': stores.map((s) => s.toJson()).toList(),
      };

  factory FormData.fromJson(Map<String, dynamic> j) => FormData(
        id: j['id'] as String,
        city: j['city'] as String,
        start: j['start'] as String,
        end: j['end'] as String?,
        closed: (j['closed'] ?? false) as bool,
        stores: ((j['stores'] ?? []) as List).map((e) => Store.fromJson(Map<String, dynamic>.from(e as Map))).toList(),
      );
}

class Stat {
  final double? avg;
  final int present, total;
  Stat(this.avg, this.present, this.total);
}

/// میانگین فقط از فروشگاه‌هایی که محصول داشتند (عدد بیشتر از صفر)
Stat calc(List<Store> stores, String cat) {
  var sum = 0.0;
  var n = 0;
  for (final s in stores) {
    final x = s.v[cat];
    if (x != null && x > 0) {
      sum += x;
      n++;
    }
  }
  return Stat(n == 0 ? null : sum / n, n, stores.length);
}

// ───────────────────────── ذخیره‌سازی ─────────────────────────
class DB extends ChangeNotifier {
  List<FormData> forms = [];
  List<String> cats = ['قند', 'نوشابه ۳۰۰', 'نوشابه ۱/۵', 'نوشیدنی گازدار', 'آب آشامیدنی', 'لیموناد', 'انرژی‌زا'];
  String name = 'کاربر';
  String pass = '';
  String? photo;
  bool autoClock = true;
  bool bio = false;
  DateTime? mBase, mSet;
  late SharedPreferences sp;

  Future<void> load() async {
    sp = await SharedPreferences.getInstance();
    try {
      final f = sp.getString('forms');
      if (f != null) {
        forms = (jsonDecode(f) as List).map((e) => FormData.fromJson(Map<String, dynamic>.from(e as Map))).toList();
      }
    } catch (_) {}
    cats = sp.getStringList('cats') ?? cats;
    name = sp.getString('name') ?? name;
    pass = sp.getString('pass') ?? '';
    photo = sp.getString('photo');
    autoClock = sp.getBool('auto') ?? true;
    bio = sp.getBool('bio') ?? false;
    final b = sp.getString('mbase');
    final s = sp.getString('mset');
    if (b != null && s != null) {
      mBase = DateTime.tryParse(b);
      mSet = DateTime.tryParse(s);
    }
  }

  void save() {
    sp.setString('forms', jsonEncode(forms.map((e) => e.toJson()).toList()));
    sp.setStringList('cats', cats);
    sp.setString('name', name);
    sp.setString('pass', pass);
    if (photo == null) {
      sp.remove('photo');
    } else {
      sp.setString('photo', photo!);
    }
    sp.setBool('auto', autoClock);
    sp.setBool('bio', bio);
    if (mBase != null && mSet != null) {
      sp.setString('mbase', mBase!.toIso8601String());
      sp.setString('mset', mSet!.toIso8601String());
    }
    notifyListeners();
  }

  /// زمان فعلی برنامه (خودکار یا دستی)
  DateTime now() {
    final r = DateTime.now();
    if (autoClock || mBase == null || mSet == null) return r;
    return mBase!.add(r.difference(mSet!));
  }

  void setAuto(bool v) {
    if (!v) {
      mBase = now();
      mSet = DateTime.now();
    }
    autoClock = v;
    save();
  }

  void setManual(DateTime d) {
    mBase = d;
    mSet = DateTime.now();
    save();
  }

  List<FormData> get openForms => forms.where((f) => !f.closed).toList();
  List<FormData> get closedForms => forms.where((f) => f.closed).toList();
  List<String> get cities {
    final s = forms.map((f) => f.city).toSet().toList();
    s.sort();
    return s;
  }

  FormData? byId(String id) {
    for (final f in forms) {
      if (f.id == id) return f;
    }
    return null;
  }

  Map<String, dynamic> exportMap() => {
        'app': 'darsad_mahsulat',
        'forms': forms.map((e) => e.toJson()).toList(),
        'cats': cats,
        'name': name,
      };

  void importMap(Map<String, dynamic> m) {
    forms = (m['forms'] as List).map((e) => FormData.fromJson(Map<String, dynamic>.from(e as Map))).toList();
    cats = List<String>.from(m['cats'] as List);
    name = (m['name'] ?? name) as String;
    save();
  }
}

final db = DB();

class Bio {
  static final _a = LocalAuthentication();
  static Future<bool> supported() async {
    try {
      return await _a.isDeviceSupported();
    } catch (_) {
      return false;
    }
  }

  static Future<bool> auth(String reason) async {
    try {
      return await _a.authenticate(
        localizedReason: reason,
        options: const AuthenticationOptions(stickyAuth: true, biometricOnly: false),
      );
    } catch (_) {
      return false;
    }
  }
}

// ───────────────────────── ابزارهای رابط ─────────────────────────
void toast(BuildContext c, String m) {
  ScaffoldMessenger.of(c).showSnackBar(SnackBar(content: Text(m)));
}

Future<bool> ask(BuildContext c, String title, String msg) async {
  final r = await showDialog<bool>(
    context: c,
    builder: (_) => AlertDialog(
      title: Text(title),
      content: Text(msg),
      actions: [
        TextButton(onPressed: () => Navigator.pop(c, false), child: const Text('انصراف')),
        FilledButton(onPressed: () => Navigator.pop(c, true), child: const Text('تأیید')),
      ],
    ),
  );
  return r ?? false;
}

class Cd extends StatelessWidget {
  final Widget child;
  const Cd({super.key, required this.child});
  @override
  Widget build(BuildContext context) => Container(
        width: double.infinity,
        padding: const EdgeInsets.all(14),
        decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(18), border: Border.all(color: kLine)),
        child: child,
      );
}

Widget h2(String t) => Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: Text(t, style: const TextStyle(fontSize: 15, fontWeight: FontWeight.bold, color: kInk)),
    );

AppBar appBar(String t, {List<Widget>? actions}) => AppBar(
      backgroundColor: kDeep,
      foregroundColor: Colors.white,
      title: Text(t, style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold)),
      actions: actions,
    );

// انتخاب تاریخ شمسی (با ساعت اختیاری)
Future<DateTime?> pickJalali(BuildContext c, DateTime init, {bool time = false}) =>
    showDialog<DateTime>(context: c, builder: (_) => _JDialog(init, time));

class _JDialog extends StatefulWidget {
  final DateTime init;
  final bool time;
  const _JDialog(this.init, this.time);
  @override
  State<_JDialog> createState() => _JDialogState();
}

class _JDialogState extends State<_JDialog> {
  late int y, m, d, h, mi;
  @override
  void initState() {
    super.initState();
    final j = toJ(widget.init);
    y = j[0];
    m = j[1];
    d = j[2];
    h = widget.init.hour;
    mi = widget.init.minute;
  }

  Widget dd(int value, List<int> items, String Function(int) label, void Function(int) on) => Expanded(
        child: Padding(
          padding: const EdgeInsets.symmetric(horizontal: 3),
          child: DropdownButton<int>(
            isExpanded: true,
            value: value,
            items: items.map((e) => DropdownMenuItem(value: e, child: Text(label(e)))).toList(),
            onChanged: (v) => setState(() => on(v!)),
          ),
        ),
      );

  @override
  Widget build(BuildContext context) {
    final years = [for (var i = toJ(widget.init)[0] - 6; i <= toJ(widget.init)[0] + 6; i++) i];
    if (d > monthLen(y, m)) d = monthLen(y, m);
    return AlertDialog(
      title: const Text('انتخاب تاریخ'),
      content: Column(mainAxisSize: MainAxisSize.min, children: [
        Row(children: [
          dd(d, [for (var i = 1; i <= monthLen(y, m); i++) i], (e) => fa(e), (v) => d = v),
          dd(m, [for (var i = 1; i <= 12; i++) i], (e) => kMonths[e - 1], (v) => m = v),
          dd(y, years, (e) => fa(e), (v) => y = v),
        ]),
        if (widget.time)
          Row(children: [
            dd(mi, [for (var i = 0; i < 60; i++) i], (e) => fa(e.toString().padLeft(2, '0')), (v) => mi = v),
            dd(h, [for (var i = 0; i < 24; i++) i], (e) => fa(e.toString().padLeft(2, '0')), (v) => h = v),
          ]),
      ]),
      actions: [
        TextButton(onPressed: () => Navigator.pop(context), child: const Text('انصراف')),
        FilledButton(onPressed: () => Navigator.pop(context, fromJ(y, m, d, h, mi)), child: const Text('تأیید')),
      ],
    );
  }
}

// ───────────────────────── گزارش (متن، اکسل) ─────────────────────────
String titleFor(String city, List<Store> s) {
  final days = s.map((e) => e.date).toSet().toList()..sort();
  if (days.isEmpty) return city;
  final js = days.map((e) => toJ(DateTime.parse(e))).toList();
  final months = js.map((j) => '${j[0]}-${j[1]}').toSet();
  String t;
  if (months.length == 1) {
    t = '${js.map((j) => j[2]).join(' و ')}/${js.first[1]}';
  } else {
    t = js.map((j) => '${j[2]}/${j[1]}').join(' و ');
  }
  return '${fa(t)} $city';
}

String reportText(String title, List<Store> s) {
  final b = StringBuffer('$title\n\nدرصد\n');
  for (final c in db.cats) {
    final st = calc(s, c);
    if (st.avg != null) b.writeln('$c ${fmtN(st.avg!)} درصد');
  }
  b.writeln('\nدرصد حضور');
  for (final c in db.cats) {
    final st = calc(s, c);
    b.writeln('$c ${fa(st.present)} مورد');
  }
  b.writeln('\nتعداد بازرسی: ${fa(s.length)}');
  return b.toString();
}

String fname(String t) => t.replaceAll(RegExp(r'[\\/:*?"<>|]'), '-').replaceAll(' ', '_');

/// اول در حافظه‌ی گوشی ذخیره می‌شود، بعد برای بررسی/پرینت باز می‌شود
Future<void> saveAndOpen(BuildContext ctx, String base, String ext, List<int> bytes) async {
  final data = Uint8List.fromList(bytes);
  final dir = await getTemporaryDirectory();
  final tmp = File('${dir.path}/$base.$ext');
  await tmp.writeAsBytes(data, flush: true);
  String? saved;
  try {
    saved = await FilePicker.platform.saveFile(dialogTitle: 'ذخیره فایل در گوشی', fileName: '$base.$ext', bytes: data);
  } catch (_) {}
  if (ctx.mounted) toast(ctx, saved == null ? 'ذخیره در گوشی انجام نشد یا لغو شد' : 'فایل در گوشی ذخیره شد');
  final r = await OpenFilex.open(tmp.path);
  if (r.type != ResultType.done && ctx.mounted) toast(ctx, 'برنامه‌ای برای باز کردن فایل پیدا نشد');
}

List<String> _hdr() => ['شماره', 'نام فروشگاه', 'نام عامل', 'کد عامل', 'تاریخ', ...db.cats];

List<String> _row(int i, Store st) => [
      fa(i + 1),
      st.name,
      st.agent,
      fa(st.code),
      jNum(DateTime.parse(st.date)),
      ...db.cats.map((c) {
        final x = st.v[c];
        return (x == null || x <= 0) ? 'موجود نبود' : fmtN(x);
      }),
    ];

List<List<String>> _summaryRows(List<Store> s) => [
      ['محصول', 'میانگین درصد', 'تعداد حضور', 'کل بازرسی'],
      for (final c in db.cats)
        [
          c,
          calc(s, c).avg == null ? '—' : fmtN(calc(s, c).avg!),
          fa(calc(s, c).present),
          fa(s.length),
        ],
    ];

Future<void> exportExcel(BuildContext ctx, String title, List<Store> s, {bool summary = true}) async {
  try {
    final ex = xl.Excel.createExcel();
    var first = true;
    xl.Sheet sheet(String name) {
      if (first) {
        ex.rename('Sheet1', name);
        first = false;
      }
      return ex[name];
    }

    if (summary) {
      final a = sheet('خلاصه');
      a.appendRow([xl.TextCellValue(title)]);
      a.appendRow([xl.TextCellValue('محصول'), xl.TextCellValue('میانگین درصد'), xl.TextCellValue('تعداد حضور'), xl.TextCellValue('کل بازرسی')]);
      for (final c in db.cats) {
        final st = calc(s, c);
        a.appendRow([
          xl.TextCellValue(c),
          st.avg == null ? xl.TextCellValue('—') : xl.DoubleCellValue(double.parse(st.avg!.toStringAsFixed(1))),
          xl.IntCellValue(st.present),
          xl.IntCellValue(st.total),
        ]);
      }
      for (var i = 0; i < 4; i++) {
        a.setColumnWidth(i, 22);
      }
    }
    final b = sheet('فروشگاه ها');
    b.appendRow(_hdr().map((e) => xl.TextCellValue(e)).toList());
    for (var i = 0; i < s.length; i++) {
      final st = s[i];
      b.appendRow([
        xl.IntCellValue(i + 1),
        xl.TextCellValue(st.name),
        xl.TextCellValue(st.agent),
        xl.TextCellValue(st.code),
        xl.TextCellValue(jNum(DateTime.parse(st.date))),
        ...db.cats.map((c) {
          final x = st.v[c];
          return (x == null || x <= 0) ? xl.TextCellValue('موجود نبود') : xl.DoubleCellValue(x);
        }),
      ]);
    }
    for (var i = 0; i < 5 + db.cats.length; i++) {
      b.setColumnWidth(i, 22);
    }
    final bytes = ex.encode();
    if (bytes == null) throw Exception('encode');
    if (!ctx.mounted) return;
    await saveAndOpen(ctx, fname(summary ? title : '$title-لیست'), 'xlsx', bytes);
  } catch (e) {
    if (ctx.mounted) toast(ctx, 'خطا در ساخت اکسل: $e');
  }
}

Future<void> exportPdf(BuildContext ctx, String title, List<Store> s, {bool summary = true}) async {
  try {
    final font = pw.Font.ttf(await rootBundle.load('assets/Vazirmatn-Regular.ttf'));
    pw.Widget cell(String t, bool head) => pw.Padding(
          padding: const pw.EdgeInsets.all(4),
          child: pw.Text(t, textDirection: pw.TextDirection.rtl, textAlign: pw.TextAlign.center, style: pw.TextStyle(font: font, fontSize: head ? 9 : 8.5)),
        );
    pw.Widget table(List<List<String>> rows) => pw.Table(
          border: pw.TableBorder.all(color: PdfColors.grey600, width: 0.5),
          children: [
            for (var i = 0; i < rows.length; i++)
              pw.TableRow(
                decoration: i == 0 ? const pw.BoxDecoration(color: PdfColors.grey300) : null,
                children: rows[i].reversed.map((t) => cell(t, i == 0)).toList(),
              ),
          ],
        );
    pw.Widget heading(String t, double size) => pw.Text(t, textDirection: pw.TextDirection.rtl, style: pw.TextStyle(font: font, fontSize: size));
    final doc = pw.Document();
    doc.addPage(pw.MultiPage(
      pageFormat: PdfPageFormat.a4.landscape,
      margin: const pw.EdgeInsets.all(24),
      textDirection: pw.TextDirection.rtl,
      theme: pw.ThemeData.withFont(base: font, bold: font),
      build: (c) => [
        heading(title, 16),
        pw.SizedBox(height: 10),
        if (summary) ...[
          table(_summaryRows(s)),
          pw.SizedBox(height: 14),
        ],
        heading('لیست بازرسی‌ها (${fa(s.length)} مورد)', 12),
        pw.SizedBox(height: 6),
        table([_hdr(), for (var i = 0; i < s.length; i++) _row(i, s[i])]),
      ],
    ));
    final bytes = await doc.save();
    if (!ctx.mounted) return;
    await saveAndOpen(ctx, fname(summary ? title : '$title-لیست'), 'pdf', bytes);
  } catch (e) {
    if (ctx.mounted) toast(ctx, 'خطا در ساخت PDF: $e');
  }
}

// ───────────────────────── شروع برنامه ─────────────────────────
Future<void> main() async {
  WidgetsFlutterBinding.ensureInitialized();
  await db.load();
  runApp(const App());
}

class App extends StatelessWidget {
  const App({super.key});
  @override
  Widget build(BuildContext context) => MaterialApp(
        title: 'سامانه درصد محصولات',
        debugShowCheckedModeBanner: false,
        theme: ThemeData(
          useMaterial3: true,
          colorScheme: ColorScheme.fromSeed(seedColor: kTeal, primary: kTeal),
          scaffoldBackgroundColor: kBg,
          inputDecorationTheme: InputDecorationTheme(
            filled: true,
            fillColor: Colors.white,
            border: OutlineInputBorder(borderRadius: BorderRadius.circular(12)),
            contentPadding: const EdgeInsets.symmetric(horizontal: 12, vertical: 12),
          ),
        ),
        builder: (c, child) => Directionality(textDirection: TextDirection.rtl, child: child!),
        home: const LoginPage(),
      );
}

// ───────────────────────── ورود ─────────────────────────
class LoginPage extends StatefulWidget {
  const LoginPage({super.key});
  @override
  State<LoginPage> createState() => _LoginState();
}

class _LoginState extends State<LoginPage> {
  final p = TextEditingController(), p2 = TextEditingController();
  String? err;
  final first = db.pass.isEmpty;

  @override
  void initState() {
    super.initState();
    if (db.bio && !first) {
      WidgetsBinding.instance.addPostFrameCallback((_) => bioLogin());
    }
  }

  Future<void> bioLogin() async {
    final ok = await Bio.auth('برای ورود، اثرانگشت یا چهره‌ی خود را تأیید کنید');
    if (ok && mounted) {
      Navigator.pushReplacement(context, MaterialPageRoute(builder: (_) => const Shell()));
    }
  }

  void go() {
    if (first) {
      if (p.text.length < 4) {
        setState(() => err = 'رمز باید حداقل ۴ کاراکتر باشد');
        return;
      }
      if (p.text != p2.text) {
        setState(() => err = 'تکرار رمز با رمز یکی نیست');
        return;
      }
      db.pass = p.text;
      db.save();
    } else if (p.text != db.pass) {
      setState(() => err = 'رمز عبور اشتباه است');
      return;
    }
    Navigator.pushReplacement(context, MaterialPageRoute(builder: (_) => const Shell()));
  }

  @override
  Widget build(BuildContext context) => Scaffold(
        body: Stack(fit: StackFit.expand, children: [
          // عکس صفحه ورود: assets/flag.png
          Container(color: const Color(0xFF000B1C)),
          Align(
            alignment: Alignment.topCenter,
            child: Padding(
              padding: const EdgeInsets.only(top: 130),
              child: ShaderMask(
                blendMode: BlendMode.dstIn,
                shaderCallback: (r) => const LinearGradient(
                  begin: Alignment.topCenter,
                  end: Alignment.bottomCenter,
                  colors: [Color(0x00000000), Color(0xFF000000), Color(0xFF000000), Color(0x00000000)],
                  stops: [0.0, 0.14, 0.86, 1.0],
                ).createShader(r),
                child: Image.asset('assets/flag.png', fit: BoxFit.contain, width: double.infinity, errorBuilder: (c, e, s) => const SizedBox()),
              ),
            ),
          ),
          Container(
            decoration: const BoxDecoration(
              gradient: LinearGradient(begin: Alignment.topCenter, end: Alignment.bottomCenter, colors: [Color(0x00000B1C), Color(0xCC000B1C)]),
            ),
          ),
          SafeArea(
            child: LayoutBuilder(
              builder: (c, k) => SingleChildScrollView(
                child: ConstrainedBox(
                  constraints: BoxConstraints(minHeight: k.maxHeight),
                  child: IntrinsicHeight(
                    child: Padding(
                      padding: const EdgeInsets.all(18),
                      child: Column(children: [
                        const SizedBox(height: 70),
                        const Text('سامانه درصد محصولات',
                            style: TextStyle(color: Colors.white, fontSize: 26, fontWeight: FontWeight.bold, shadows: [Shadow(blurRadius: 6, color: Colors.black54)])),
                        const Spacer(),
                        Container(
                          padding: const EdgeInsets.all(18),
                          decoration: BoxDecoration(color: Colors.white.withValues(alpha: 0.94), borderRadius: BorderRadius.circular(24)),
                          child: Column(crossAxisAlignment: CrossAxisAlignment.stretch, children: [
                            Text(first ? 'ایجاد رمز عبور' : 'ورود به برنامه', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold)),
                            const SizedBox(height: 12),
                            TextField(controller: p, obscureText: true, decoration: const InputDecoration(labelText: 'رمز عبور'), onSubmitted: (_) {
                              if (!first) go();
                            }),
                            if (first) ...[
                              const SizedBox(height: 10),
                              TextField(controller: p2, obscureText: true, decoration: const InputDecoration(labelText: 'تکرار رمز عبور'), onSubmitted: (_) => go()),
                            ],
                            if (err != null) Padding(padding: const EdgeInsets.only(top: 8), child: Text(err!, style: const TextStyle(color: kRed))),
                            const SizedBox(height: 14),
                            FilledButton(
                              style: FilledButton.styleFrom(minimumSize: const Size.fromHeight(50)),
                              onPressed: go,
                              child: Text(first ? 'ذخیره و ورود' : 'ورود', style: const TextStyle(fontSize: 16)),
                            ),
                            if (db.bio && !first) ...[
                              const SizedBox(height: 8),
                              OutlinedButton.icon(
                                style: OutlinedButton.styleFrom(minimumSize: const Size.fromHeight(48)),
                                onPressed: bioLogin,
                                icon: const Icon(Icons.fingerprint),
                                label: const Text('ورود با اثرانگشت / چهره'),
                              ),
                            ],
                          ]),
                        ),
                      ]),
                    ),
                  ),
                ),
              ),
            ),
          ),
        ]),
      );
}

// ───────────────────────── قاب اصلی با نوار پایین ─────────────────────────
class Shell extends StatefulWidget {
  const Shell({super.key});
  @override
  State<Shell> createState() => _ShellState();
}

class _ShellState extends State<Shell> {
  int i = 0;
  @override
  Widget build(BuildContext context) {
    const pages = {0: 0, 2: 1, 3: 2};
    return Scaffold(
      body: IndexedStack(index: pages[i] ?? 0, children: const [Dashboard(), ArchivePage(), ComparePage()]),
      bottomNavigationBar: NavigationBar(
        selectedIndex: i,
        onDestinationSelected: (n) {
          if (n == 1) {
            Navigator.push(context, MaterialPageRoute(builder: (_) => const NewFormPage()));
          } else {
            setState(() => i = n);
          }
        },
        destinations: const [
          NavigationDestination(icon: Icon(Icons.home_outlined), selectedIcon: Icon(Icons.home), label: 'خانه'),
          NavigationDestination(icon: Icon(Icons.add_circle_outline), label: 'فرم جدید'),
          NavigationDestination(icon: Icon(Icons.inventory_2_outlined), selectedIcon: Icon(Icons.inventory_2), label: 'بایگانی'),
          NavigationDestination(icon: Icon(Icons.bar_chart_outlined), selectedIcon: Icon(Icons.bar_chart), label: 'مقایسه'),
        ],
      ),
    );
  }
}

// ───────────────────────── داشبورد ─────────────────────────
class Dashboard extends StatefulWidget {
  const Dashboard({super.key});
  @override
  State<Dashboard> createState() => _DashState();
}

class _DashState extends State<Dashboard> {
  Timer? t;
  @override
  void initState() {
    super.initState();
    t = Timer.periodic(const Duration(seconds: 30), (_) {
      if (mounted) setState(() {});
    });
  }

  @override
  void dispose() {
    t?.cancel();
    super.dispose();
  }

  Widget stat(String v, String l) => Expanded(
        child: Container(
          padding: const EdgeInsets.all(12),
          decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(16), border: Border.all(color: kLine)),
          child: Column(children: [
            Text(v, style: const TextStyle(fontSize: 22, fontWeight: FontWeight.bold, color: kTeal)),
            Text(l, style: const TextStyle(fontSize: 12, color: kMuted)),
          ]),
        ),
      );

  Widget tile(IconData ic, String t, String sub, VoidCallback on) => InkWell(
        borderRadius: BorderRadius.circular(18),
        onTap: on,
        child: Container(
          padding: const EdgeInsets.all(14),
          decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(18), border: Border.all(color: kLine)),
          child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Container(
              width: 40,
              height: 40,
              decoration: BoxDecoration(color: const Color(0xFFE3F1EF), borderRadius: BorderRadius.circular(12)),
              child: Icon(ic, color: kTeal),
            ),
            const SizedBox(height: 10),
            Text(t, style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
            Text(sub, style: const TextStyle(fontSize: 12, color: kMuted)),
          ]),
        ),
      );

  void finish(FormData f) async {
    if (f.stores.isEmpty) {
      toast(context, 'هنوز فروشگاهی ثبت نشده است');
      return;
    }
    if (!await ask(context, 'پایان فرم', 'فرم بسته می‌شود و محاسبه انجام می‌شود. ادامه می‌دهید؟')) return;
    f.closed = true;
    f.end = iso(db.now());
    db.save();
    if (!mounted) return;
    Navigator.push(context, MaterialPageRoute(builder: (_) => ReportPage(ids: [f.id])));
  }

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final now = db.now();
          final open = db.openForms;
          final closed = db.closedForms..sort((a, b) => (a.end ?? '').compareTo(b.end ?? ''));
          final last = closed.isEmpty ? null : closed.last;
          final storeCount = open.fold<int>(0, (s, f) => s + f.stores.length);
          return Column(children: [
            Container(
              padding: EdgeInsets.fromLTRB(18, MediaQuery.of(c).padding.top + 16, 18, 22),
              decoration: const BoxDecoration(color: kDeep, borderRadius: BorderRadius.vertical(bottom: Radius.circular(24))),
              child: Row(children: [
                CircleAvatar(
                  radius: 26,
                  backgroundColor: const Color(0xFF14706A),
                  backgroundImage: db.photo != null && File(db.photo!).existsSync() ? FileImage(File(db.photo!)) : null,
                  child: db.photo != null && File(db.photo!).existsSync() ? null : const Icon(Icons.person, color: Colors.white),
                ),
                const SizedBox(width: 12),
                Expanded(
                  child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                    Text(db.name, style: const TextStyle(color: Colors.white, fontSize: 20, fontWeight: FontWeight.bold)),
                    Text('${jFull(now)} · ${hm(now)}', style: const TextStyle(color: Color(0xFFCFE6E3), fontSize: 13)),
                  ]),
                ),
                IconButton(
                  style: IconButton.styleFrom(backgroundColor: const Color(0xFF14706A)),
                  icon: const Icon(Icons.settings, color: Colors.white),
                  onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => const SettingsPage())),
                ),
              ]),
            ),
            Expanded(
              child: ListView(padding: const EdgeInsets.all(18), children: [
                Row(children: [
                  stat(fa(storeCount), 'فروشگاه ثبت‌شده'),
                  const SizedBox(width: 10),
                  stat(fa(db.cats.length), 'دسته محصول'),
                  const SizedBox(width: 10),
                  stat(fa(open.length), 'فرم باز'),
                ]),
                const SizedBox(height: 14),
                if (open.isEmpty)
                  Cd(
                    child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                      h2('فرم در حال انجام'),
                      const Text('فرم بازی ندارید.', style: TextStyle(color: kMuted)),
                      const SizedBox(height: 10),
                      FilledButton(onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => const NewFormPage())), child: const Text('فرم جدید')),
                    ]),
                  ),
                for (final f in open) ...[
                  Cd(
                    child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                      Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
                        h2('فرم در حال انجام'),
                        Text('شروع ${jFull(DateTime.parse(f.start))}', style: const TextStyle(fontSize: 12, color: kMuted)),
                      ]),
                      Text(f.city, style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold)),
                      Text('${fa(f.stores.length)} فروشگاه ثبت‌شده', style: const TextStyle(color: kMuted)),
                      const SizedBox(height: 12),
                      Row(children: [
                        Expanded(child: FilledButton(onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => FormPage(id: f.id))), child: const Text('ادامه فرم'))),
                        const SizedBox(width: 10),
                        Expanded(child: OutlinedButton(onPressed: () => finish(f), child: const Text('پایان فرم'))),
                      ]),
                    ]),
                  ),
                  const SizedBox(height: 14),
                ],
                GridView.count(
                  crossAxisCount: 2,
                  shrinkWrap: true,
                  physics: const NeverScrollableScrollPhysics(),
                  mainAxisSpacing: 12,
                  crossAxisSpacing: 12,
                  childAspectRatio: 1.35,
                  children: [
                    tile(Icons.add, 'فرم جدید', 'شروع ثبت یک شهر', () => Navigator.push(context, MaterialPageRoute(builder: (_) => const NewFormPage()))),
                    tile(Icons.inventory_2_outlined, 'بایگانی', 'جست‌وجو و گزارش بین دو تاریخ', () => Navigator.push(context, MaterialPageRoute(builder: (_) => const ArchivePage(standalone: true)))),
                    tile(Icons.bar_chart, 'مقایسه فروش', 'مقایسه دو ماه یک شهر', () => Navigator.push(context, MaterialPageRoute(builder: (_) => const ComparePage(standalone: true)))),
                    tile(Icons.settings_outlined, 'تنظیمات', 'پروفایل، تاریخ، رمز، پشتیبان', () => Navigator.push(context, MaterialPageRoute(builder: (_) => const SettingsPage()))),
                  ],
                ),
                if (last != null) ...[
                  const SizedBox(height: 14),
                  InkWell(
                    onTap: () => Navigator.push(context, MaterialPageRoute(builder: (_) => ReportPage(ids: [last.id]))),
                    child: Cd(
                      child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                        h2('آخرین گزارش'),
                        Text(titleFor(last.city, last.stores)),
                      ]),
                    ),
                  ),
                ],
              ]),
            ),
          ]);
        },
      );
}

// ───────────────────────── فرم جدید ─────────────────────────
class NewFormPage extends StatefulWidget {
  const NewFormPage({super.key});
  @override
  State<NewFormPage> createState() => _NewFormState();
}

class _NewFormState extends State<NewFormPage> {
  final city = TextEditingController();

  void start() {
    final c = city.text.trim();
    if (c.isEmpty) {
      toast(context, 'نام شهر را وارد کنید');
      return;
    }
    final f = FormData(id: DateTime.now().millisecondsSinceEpoch.toString(), city: c, start: iso(db.now()));
    db.forms.add(f);
    db.save();
    Navigator.pushReplacement(context, MaterialPageRoute(builder: (_) => FormPage(id: f.id)));
  }

  @override
  Widget build(BuildContext context) => Scaffold(
        appBar: appBar('فرم جدید'),
        body: ListView(padding: const EdgeInsets.all(18), children: [
          Cd(
            child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
              h2('شهر'),
              TextField(controller: city, decoration: const InputDecoration(hintText: 'مثلاً سبزوار و حومه')),
              if (db.cities.isNotEmpty) ...[
                const SizedBox(height: 10),
                const Text('شهرهای قبلی:', style: TextStyle(color: kMuted, fontSize: 12)),
                Wrap(spacing: 8, children: [for (final c in db.cities) ActionChip(label: Text(c), onPressed: () => setState(() => city.text = c))]),
              ],
              const SizedBox(height: 10),
              Text('تاریخ شروع: ${jFull(db.now())}', style: const TextStyle(color: kMuted)),
            ]),
          ),
          const SizedBox(height: 14),
          FilledButton(style: FilledButton.styleFrom(minimumSize: const Size.fromHeight(50)), onPressed: start, child: const Text('شروع')),
        ]),
      );
}

// ───────────────────────── صفحه‌ی فرم در حال انجام ─────────────────────────
class FormPage extends StatelessWidget {
  final String id;
  const FormPage({super.key, required this.id});

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final f = db.byId(id);
          if (f == null) return const Scaffold(body: Center(child: Text('فرم پیدا نشد')));
          return Scaffold(
            appBar: appBar(f.city),
            body: Column(children: [
              Padding(
                padding: const EdgeInsets.all(18),
                child: Cd(
                  child: Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
                    Text('شروع ${jFull(DateTime.parse(f.start))}', style: const TextStyle(color: kMuted)),
                    Text('${fa(f.stores.length)} فروشگاه', style: const TextStyle(fontWeight: FontWeight.bold, color: kTeal)),
                  ]),
                ),
              ),
              Expanded(
                child: f.stores.isEmpty
                    ? const Center(child: Text('هنوز فروشگاهی ثبت نشده', style: TextStyle(color: kMuted)))
                    : ListView.builder(
                        padding: const EdgeInsets.symmetric(horizontal: 18),
                        itemCount: f.stores.length,
                        itemBuilder: (c, i) {
                          final s = f.stores[i];
                          final sub = [if (s.agent.isNotEmpty) s.agent, if (s.code.isNotEmpty) 'کد ${fa(s.code)}', jNum(DateTime.parse(s.date))].join(' · ');
                          return Container(
                            margin: const EdgeInsets.only(bottom: 8),
                            decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(14), border: Border.all(color: kLine)),
                            child: ListTile(
                              leading: CircleAvatar(backgroundColor: const Color(0xFFE3F1EF), child: Text(fa(i + 1), style: const TextStyle(color: kTeal, fontWeight: FontWeight.bold))),
                              title: Text(s.name.isEmpty ? 'فروشگاه ${fa(i + 1)}' : s.name),
                              subtitle: Text(sub, style: const TextStyle(fontSize: 12)),
                              trailing: Row(mainAxisSize: MainAxisSize.min, children: [
                                IconButton(icon: const Icon(Icons.edit_outlined), onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => StorePage(formId: f.id, index: i)))),
                                IconButton(
                                  icon: const Icon(Icons.delete_outline, color: kRed),
                                  onPressed: () async {
                                    if (await ask(context, 'حذف فروشگاه', 'فروشگاه ${fa(i + 1)} حذف شود؟ شماره‌های بعدی جابه‌جا می‌شوند.')) {
                                      f.stores.removeAt(i);
                                      db.save();
                                    }
                                  },
                                ),
                              ]),
                            ),
                          );
                        },
                      ),
              ),
              SafeArea(
                child: Padding(
                  padding: const EdgeInsets.all(14),
                  child: Column(mainAxisSize: MainAxisSize.min, children: [
                    FilledButton.icon(
                      style: FilledButton.styleFrom(minimumSize: const Size.fromHeight(50)),
                      icon: const Icon(Icons.add),
                      label: const Text('افزودن فروشگاه'),
                      onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => StorePage(formId: f.id))),
                    ),
                    const SizedBox(height: 8),
                    Row(children: [
                      Expanded(
                        child: OutlinedButton(
                          onPressed: () async {
                            if (f.stores.isEmpty) {
                              toast(context, 'هنوز فروشگاهی ثبت نشده است');
                              return;
                            }
                            if (!await ask(context, 'پایان فرم', 'فرم بسته می‌شود و محاسبه انجام می‌شود. ادامه می‌دهید؟')) return;
                            f.closed = true;
                            f.end = iso(db.now());
                            db.save();
                            if (!context.mounted) return;
                            Navigator.pushReplacement(context, MaterialPageRoute(builder: (_) => ReportPage(ids: [f.id])));
                          },
                          child: const Text('پایان فرم'),
                        ),
                      ),
                      const SizedBox(width: 8),
                      Expanded(
                        child: OutlinedButton(
                          style: OutlinedButton.styleFrom(foregroundColor: kRed),
                          onPressed: () async {
                            if (await ask(context, 'حذف فرم', 'کل فرم و همه‌ی فروشگاه‌های آن حذف می‌شود. مطمئنید؟')) {
                              db.forms.removeWhere((e) => e.id == f.id);
                              db.save();
                              if (context.mounted) Navigator.pop(context);
                            }
                          },
                          child: const Text('حذف فرم'),
                        ),
                      ),
                    ]),
                  ]),
                ),
              ),
            ]),
          );
        },
      );
}

// ───────────────────────── ثبت / ویرایش فروشگاه ─────────────────────────
class StorePage extends StatefulWidget {
  final String formId;
  final int? index;
  const StorePage({super.key, required this.formId, this.index});
  @override
  State<StorePage> createState() => _StoreState();
}

class _StoreState extends State<StorePage> {
  late FormData f;
  final name = TextEditingController(), agent = TextEditingController(), code = TextEditingController();
  final ctrl = <String, TextEditingController>{};
  final na = <String>{};
  bool tried = false;

  @override
  void initState() {
    super.initState();
    f = db.byId(widget.formId)!;
    final old = widget.index == null ? null : f.stores[widget.index!];
    if (old != null) {
      name.text = old.name;
      agent.text = old.agent;
      code.text = old.code;
    }
    for (final c in db.cats) {
      final x = old?.v[c];
      ctrl[c] = TextEditingController(text: x == null || x <= 0 ? '' : fmtN(x).replaceAll('٫', '.'));
      if (old != null && (x == null || x <= 0)) na.add(c);
    }
  }

  String? err(String c) {
    if (na.contains(c)) return null;
    final t = ctrl[c]!.text.trim();
    if (t.isEmpty) return tried ? 'عدد را وارد کنید یا «موجود نبود» را بزنید' : null;
    final v = parseNum(t);
    if (v == null) return 'عدد نامعتبر است';
    if (v < 0 || v > 100) return 'عدد باید بین ۰ تا ۱۰۰ باشد';
    return null;
  }

  void save(bool next) {
    setState(() => tried = true);
    if (db.cats.any((c) => err(c) != null)) {
      toast(context, 'ورودی‌های قرمز را اصلاح کنید');
      return;
    }
    final v = <String, double?>{};
    for (final c in db.cats) {
      if (na.contains(c)) {
        v[c] = null;
      } else {
        final x = parseNum(ctrl[c]!.text)!;
        v[c] = x <= 0 ? null : x;
      }
    }
    if (widget.index == null) {
      f.stores.add(Store(name: name.text.trim(), agent: agent.text.trim(), code: lat(code.text.trim()), date: iso(db.now()), v: v));
    } else {
      final s = f.stores[widget.index!];
      s.name = name.text.trim();
      s.agent = agent.text.trim();
      s.code = lat(code.text.trim());
      s.v = v;
    }
    db.save();
    if (widget.index != null || !next) {
      Navigator.pop(context);
    } else {
      Navigator.pushReplacement(context, MaterialPageRoute(builder: (_) => StorePage(formId: f.id)));
      toast(context, 'فروشگاه ذخیره شد');
    }
  }

  @override
  Widget build(BuildContext context) {
    final n = widget.index == null ? f.stores.length + 1 : widget.index! + 1;
    return Scaffold(
      appBar: appBar('فروشگاه ${fa(n)} · ${f.city}'),
      body: Column(children: [
        Expanded(
          child: ListView(padding: const EdgeInsets.all(18), children: [
            Cd(
              child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                h2('اطلاعات فروشگاه'),
                TextField(controller: name, decoration: const InputDecoration(labelText: 'نام فروشگاه (اختیاری)')),
                const SizedBox(height: 10),
                Row(children: [
                  Expanded(child: TextField(controller: agent, decoration: const InputDecoration(labelText: 'نام عامل'))),
                  const SizedBox(width: 10),
                  Expanded(child: TextField(controller: code, keyboardType: TextInputType.number, decoration: const InputDecoration(labelText: 'کد عامل'))),
                ]),
              ]),
            ),
            const SizedBox(height: 14),
            Cd(
              child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                h2('درصد سهم محصولات'),
                for (var i = 0; i < db.cats.length; i++) ...[
                  Builder(builder: (_) {
                    final c = db.cats[i];
                    final e = err(c);
                    final isNa = na.contains(c);
                    return Padding(
                      padding: const EdgeInsets.only(bottom: 10),
                      child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                        Row(children: [
                          Container(width: 10, height: 10, decoration: BoxDecoration(color: palOf(i)[1], shape: BoxShape.circle)),
                          const SizedBox(width: 8),
                          Expanded(child: Text(c, style: const TextStyle(fontSize: 15))),
                          SizedBox(
                            width: 84,
                            child: TextField(
                              controller: ctrl[c],
                              enabled: !isNa,
                              textAlign: TextAlign.center,
                              keyboardType: const TextInputType.numberWithOptions(decimal: true),
                              decoration: InputDecoration(
                                isDense: true,
                                hintText: isNa ? '—' : '٪',
                                enabledBorder: OutlineInputBorder(borderRadius: BorderRadius.circular(12), borderSide: BorderSide(color: e != null ? kRed : Colors.grey, width: e != null ? 2 : 1)),
                              ),
                              onChanged: (_) => setState(() {}),
                            ),
                          ),
                          const SizedBox(width: 8),
                          FilterChip(
                            label: const Text('موجود نبود', style: TextStyle(fontSize: 12)),
                            selected: isNa,
                            onSelected: (v) => setState(() {
                              if (v) {
                                na.add(c);
                                ctrl[c]!.clear();
                              } else {
                                na.remove(c);
                              }
                            }),
                          ),
                        ]),
                        if (e != null) Padding(padding: const EdgeInsets.only(top: 4, right: 18), child: Text(e, style: const TextStyle(color: kRed, fontSize: 12))),
                      ]),
                    );
                  }),
                ],
                const Text('عدد ۰ هم یعنی محصول موجود نبود', style: TextStyle(fontSize: 12, color: kMuted)),
              ]),
            ),
          ]),
        ),
        SafeArea(
          child: Padding(
            padding: const EdgeInsets.all(14),
            child: Row(children: [
              if (widget.index == null) Expanded(flex: 2, child: OutlinedButton(onPressed: () => save(false), child: const Text('ذخیره و بازگشت'))),
              if (widget.index == null) const SizedBox(width: 10),
              Expanded(
                flex: 3,
                child: FilledButton(
                  style: FilledButton.styleFrom(minimumSize: const Size.fromHeight(50)),
                  onPressed: () => save(true),
                  child: Text(widget.index == null ? 'ذخیره و فروشگاه بعدی' : 'ذخیره تغییرات'),
                ),
              ),
            ]),
          ),
        ),
      ]),
    );
  }
}

// ───────────────────────── گزارش ─────────────────────────
class Entry {
  final FormData f;
  final int i;
  Entry(this.f, this.i);
  Store get s => f.stores[i];
}

List<Entry> collect(List<String> ids, DateTime? from, DateTime? to) {
  final out = <Entry>[];
  for (final id in ids) {
    final f = db.byId(id);
    if (f == null) continue;
    for (var i = 0; i < f.stores.length; i++) {
      final d = DateTime.parse(f.stores[i].date);
      if (from != null && d.isBefore(from)) continue;
      if (to != null && d.isAfter(to)) continue;
      out.add(Entry(f, i));
    }
  }
  return out;
}

class ReportPage extends StatelessWidget {
  final List<String> ids;
  final DateTime? from, to;
  final String? titleOverride;
  const ReportPage({super.key, required this.ids, this.from, this.to, this.titleOverride});

  Widget chip(String cat, int i, double? x) => Container(
        padding: const EdgeInsets.symmetric(horizontal: 6, vertical: 3),
        decoration: BoxDecoration(color: kBg, borderRadius: BorderRadius.circular(8)),
        child: Row(mainAxisSize: MainAxisSize.min, children: [
          Container(width: 8, height: 8, decoration: BoxDecoration(color: palOf(i)[1], shape: BoxShape.circle)),
          const SizedBox(width: 4),
          Text('$cat ${x == null || x <= 0 ? '—' : fmtN(x)}', style: const TextStyle(fontSize: 11)),
        ]),
      );

  Widget list(BuildContext context, List<Entry> es, String title) {
    final stores = es.map((e) => e.s).toList();
    return ListView(padding: const EdgeInsets.all(18), children: [
      Cd(
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          h2('${fa(es.length)} بازرسی انجام‌شده'),
          const Text('خروجی لیست بازرسی‌ها (بدون نمودار):', style: TextStyle(color: kMuted, fontSize: 12)),
          const SizedBox(height: 8),
          Row(children: [
            Expanded(child: OutlinedButton.icon(onPressed: () => exportExcel(context, title, stores, summary: false), icon: const Icon(Icons.table_chart_outlined), label: const Text('اکسل'))),
            const SizedBox(width: 8),
            Expanded(child: OutlinedButton.icon(onPressed: () => exportPdf(context, title, stores, summary: false), icon: const Icon(Icons.picture_as_pdf_outlined), label: const Text('PDF'))),
          ]),
        ]),
      ),
      const SizedBox(height: 12),
      for (var k = 0; k < es.length; k++)
        Container(
          margin: const EdgeInsets.only(bottom: 10),
          padding: const EdgeInsets.all(12),
          decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(14), border: Border.all(color: kLine)),
          child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Row(children: [
              CircleAvatar(radius: 16, backgroundColor: const Color(0xFFE3F1EF), child: Text(fa(k + 1), style: const TextStyle(color: kTeal, fontWeight: FontWeight.bold, fontSize: 12))),
              const SizedBox(width: 10),
              Expanded(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  Text(es[k].s.name.isEmpty ? 'فروشگاه ${fa(k + 1)}' : es[k].s.name, style: const TextStyle(fontWeight: FontWeight.bold)),
                  Text(
                    [if (es[k].s.agent.isNotEmpty) es[k].s.agent, if (es[k].s.code.isNotEmpty) 'کد ${fa(es[k].s.code)}', jNum(DateTime.parse(es[k].s.date))].join(' · '),
                    style: const TextStyle(fontSize: 12, color: kMuted),
                  ),
                ]),
              ),
              IconButton(
                tooltip: 'ویرایش',
                icon: const Icon(Icons.edit_outlined),
                onPressed: () => Navigator.push(context, MaterialPageRoute(builder: (_) => StorePage(formId: es[k].f.id, index: es[k].i))),
              ),
              IconButton(
                tooltip: 'حذف',
                icon: const Icon(Icons.delete_outline, color: kRed),
                onPressed: () async {
                  if (await ask(context, 'حذف فروشگاه', 'این بازرسی حذف شود؟ آمار و نمودارها به‌روز می‌شوند.')) {
                    es[k].f.stores.removeAt(es[k].i);
                    db.save();
                  }
                },
              ),
            ]),
            const SizedBox(height: 8),
            Wrap(spacing: 6, runSpacing: 6, children: [for (var i = 0; i < db.cats.length; i++) chip(db.cats[i], i, es[k].s.v[db.cats[i]])]),
          ]),
        ),
    ]);
  }

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final es = collect(ids, from, to);
          final stores = es.map((e) => e.s).toList();
          final cities = ids.map((i) => db.byId(i)?.city).whereType<String>().toSet();
          final title = titleOverride ?? titleFor(cities.length == 1 ? cities.first : 'چند شهر', stores);
          return DefaultTabController(
            length: 2,
            child: Scaffold(
              appBar: AppBar(
                backgroundColor: kDeep,
                foregroundColor: Colors.white,
                title: Text(title, style: const TextStyle(fontSize: 16, fontWeight: FontWeight.bold)),
                actions: [
                  IconButton(
                    tooltip: 'کپی گزارش',
                    icon: const Icon(Icons.copy),
                    onPressed: () {
                      Clipboard.setData(ClipboardData(text: reportText(title, stores)));
                      toast(c, 'گزارش کپی شد');
                    },
                  ),
                  IconButton(tooltip: 'اکسل کامل', icon: const Icon(Icons.table_chart_outlined), onPressed: () => exportExcel(c, title, stores)),
                  IconButton(tooltip: 'PDF کامل', icon: const Icon(Icons.picture_as_pdf_outlined), onPressed: () => exportPdf(c, title, stores)),
                ],
                bottom: const TabBar(
                  labelColor: Colors.white,
                  unselectedLabelColor: Color(0xB3FFFFFF),
                  indicatorColor: Colors.white,
                  tabs: [Tab(text: 'بازرسی‌های انجام‌شده'), Tab(text: 'نمودارها')],
                ),
              ),
              body: es.isEmpty
                  ? const Center(child: Text('بازرسی‌ای وجود ندارد', style: TextStyle(color: kMuted)))
                  : TabBarView(children: [list(c, es, title), ReportView(stores: stores)]),
            ),
          );
        },
      );
}

class ReportView extends StatefulWidget {
  final List<Store> stores;
  const ReportView({super.key, required this.stores});
  @override
  State<ReportView> createState() => _RVState();
}

class _RVState extends State<ReportView> {
  String? sel;

  @override
  Widget build(BuildContext context) {
    final s = widget.stores;
    final cats = db.cats;
    if (cats.isEmpty) return const Center(child: Text('دسته‌ای تعریف نشده'));
    if (sel == null || !cats.contains(sel)) sel = cats.first;
    final selIdx = cats.indexOf(sel!);

    // نمودار دایره‌ای میانگین‌ها
    final pieSecs = <PieChartSectionData>[];
    for (var i = 0; i < cats.length; i++) {
      final st = calc(s, cats[i]);
      if (st.avg == null) continue;
      pieSecs.add(PieChartSectionData(
        value: st.avg!,
        radius: 135,
        title: '${cats[i]}\n${fmtN(st.avg!)}٪',
        titlePositionPercentageOffset: 0.62,
        titleStyle: const TextStyle(color: Colors.white, fontSize: 11, fontWeight: FontWeight.bold, shadows: [Shadow(blurRadius: 3, color: Colors.black87)]),
        gradient: LinearGradient(begin: Alignment.topLeft, end: Alignment.bottomRight, colors: palOf(i)),
      ));
    }

    // حضور محصول انتخاب‌شده
    final sst = calc(s, sel!);
    final absent = sst.total - sst.present;

    final days = s.map((e) => e.date).toSet();

    final dd = DropdownButton<String>(
      isExpanded: true,
      value: sel,
      items: cats.map((c) => DropdownMenuItem(value: c, child: Text(c))).toList(),
      onChanged: (v) => setState(() => sel = v),
    );

    return ListView(padding: const EdgeInsets.all(18), children: [
      Row(children: [
        Expanded(child: _tile('${fa(s.length)}', 'کل بازرسی‌ها')),
        const SizedBox(width: 10),
        Expanded(child: _tile('${fa(days.length)}', 'روز')),
      ]),
      const SizedBox(height: 14),
      Cd(
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          h2('میانگین درصد هر محصول'),
          if (pieSecs.isEmpty)
            const Padding(padding: EdgeInsets.all(20), child: Center(child: Text('داده‌ای نیست')))
          else
            SizedBox(height: 330, child: PieChart(PieChartData(sectionsSpace: 2, centerSpaceRadius: 0, sections: pieSecs))),
        ]),
      ),
      const SizedBox(height: 14),
      Cd(
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          h2('حضور محصول در فروشگاه‌ها'),
          dd,
          const SizedBox(height: 8),
          if (sst.total == 0)
            const Padding(padding: EdgeInsets.all(20), child: Center(child: Text('داده‌ای نیست')))
          else
            SizedBox(
              height: 240,
              child: Stack(alignment: Alignment.center, children: [
                PieChart(PieChartData(sectionsSpace: 2, centerSpaceRadius: 58, sections: [
                  if (sst.present > 0)
                    PieChartSectionData(
                      value: sst.present.toDouble(),
                      radius: 60,
                      title: '${fa(sst.present)} مورد',
                      titleStyle: const TextStyle(color: Colors.white, fontWeight: FontWeight.bold, fontSize: 12, shadows: [Shadow(blurRadius: 3, color: Colors.black87)]),
                      gradient: LinearGradient(begin: Alignment.topLeft, end: Alignment.bottomRight, colors: palOf(selIdx)),
                    ),
                  if (absent > 0)
                    PieChartSectionData(
                      value: absent.toDouble(),
                      radius: 60,
                      title: '${fa(absent)} مورد',
                      titleStyle: const TextStyle(color: Colors.white, fontWeight: FontWeight.bold, fontSize: 12, shadows: [Shadow(blurRadius: 3, color: Colors.black87)]),
                      gradient: const LinearGradient(begin: Alignment.topLeft, end: Alignment.bottomRight, colors: [Color(0xFF2B3A3A), Color(0xFF5B6B6A), Color(0xFFB4C0BF)]),
                    ),
                ])),
                Text('${fa(sst.present)} از ${fa(sst.total)}', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold)),
              ]),
            ),
        ]),
      ),
      const SizedBox(height: 14),
      Cd(
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          h2('مقایسه‌ی درصدها'),
          for (var i = 0; i < cats.length; i++) _bar(cats[i], calc(s, cats[i]).avg, palOf(i)),
        ]),
      ),
      const SizedBox(height: 14),
      Cd(
        child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
          h2('حضور محصولات از ${fa(s.length)} بازرسی'),
          for (var i = 0; i < cats.length; i++) _presBar(cats[i], calc(s, cats[i]).present, s.length, palOf(i)),
        ]),
      ),
    ]);
  }

  Widget _presBar(String name, int present, int total, List<Color> pal) => Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child: Row(children: [
          SizedBox(width: 96, child: Text(name, style: const TextStyle(fontSize: 13))),
          Expanded(
            child: Container(
              height: 12,
              decoration: BoxDecoration(color: const Color(0xFFE6EAE6), borderRadius: BorderRadius.circular(6)),
              alignment: AlignmentDirectional.centerStart,
              child: (total == 0 || present == 0)
                  ? null
                  : FractionallySizedBox(
                      widthFactor: (present / total).clamp(0.0, 1.0),
                      child: Container(
                        decoration: BoxDecoration(
                          borderRadius: BorderRadius.circular(6),
                          gradient: LinearGradient(begin: Alignment.centerRight, end: Alignment.centerLeft, colors: [pal[0], pal[2]]),
                        ),
                      ),
                    ),
            ),
          ),
          SizedBox(width: 64, child: Text('${fa(present)} از ${fa(total)}', textAlign: TextAlign.end, style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 12))),
        ]),
      );

  Widget _tile(String v, String l) => Container(
        padding: const EdgeInsets.all(12),
        decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(16), border: Border.all(color: kLine)),
        child: Column(children: [
          Text(v, style: const TextStyle(fontSize: 22, fontWeight: FontWeight.bold, color: kTeal)),
          Text(l, style: const TextStyle(fontSize: 12, color: kMuted)),
        ]),
      );

  Widget _bar(String name, double? avg, List<Color> pal) => Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child: Row(children: [
          SizedBox(width: 96, child: Text(name, style: const TextStyle(fontSize: 13))),
          Expanded(
            child: Container(
              height: 12,
              decoration: BoxDecoration(color: const Color(0xFFE6EAE6), borderRadius: BorderRadius.circular(6)),
              alignment: AlignmentDirectional.centerStart,
              child: avg == null
                  ? null
                  : FractionallySizedBox(
                      widthFactor: (avg / 100).clamp(0.0, 1.0),
                      child: Container(
                        decoration: BoxDecoration(
                          borderRadius: BorderRadius.circular(6),
                          gradient: LinearGradient(begin: Alignment.centerRight, end: Alignment.centerLeft, colors: [pal[0], pal[2]]),
                        ),
                      ),
                    ),
            ),
          ),
          SizedBox(width: 52, child: Text(avg == null ? '—' : '${fmtN(avg)}٪', textAlign: TextAlign.end, style: const TextStyle(fontWeight: FontWeight.bold, fontSize: 13))),
        ]),
      );
}

// ───────────────────────── بایگانی ─────────────────────────
class ArchivePage extends StatefulWidget {
  final bool standalone;
  const ArchivePage({super.key, this.standalone = false});
  @override
  State<ArchivePage> createState() => _ArchiveState();
}

class _ArchiveState extends State<ArchivePage> {
  final q = TextEditingController();
  DateTime? from, to;

  bool match(FormData f) {
    final t = lat(q.text.trim());
    if (t.isEmpty) return true;
    return lat(f.city).contains(t) ||
        lat(jNum(DateTime.parse(f.start))).contains(t) ||
        (f.end != null && lat(jNum(DateTime.parse(f.end!))).contains(t));
  }

  Future<void> pick(bool isFrom) async {
    final d = await pickJalali(context, (isFrom ? from : to) ?? db.now());
    if (d != null) setState(() => isFrom ? from = DateTime(d.year, d.month, d.day) : to = DateTime(d.year, d.month, d.day));
  }

  void rangeReport() {
    final city = q.text.trim();
    final ids = <String>[];
    for (final f in db.closedForms) {
      if (city.isNotEmpty && !lat(f.city).contains(lat(city))) continue;
      ids.add(f.id);
    }
    if (collect(ids, from, to).isEmpty) {
      toast(context, 'در این بازه فروشگاهی ثبت نشده');
      return;
    }
    final t = 'گزارش ${from == null ? '' : 'از ${jNum(from!)} '}${to == null ? '' : 'تا ${jNum(to!)}'}${city.isEmpty ? '' : ' $city'}'.trim();
    Navigator.push(context, MaterialPageRoute(builder: (_) => ReportPage(ids: ids, from: from, to: to, titleOverride: t)));
  }

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final list = db.closedForms.where(match).toList()..sort((a, b) => (b.end ?? '').compareTo(a.end ?? ''));
          return Scaffold(
            appBar: appBar('بایگانی'),
            body: ListView(padding: const EdgeInsets.all(18), children: [
              TextField(
                controller: q,
                onChanged: (_) => setState(() {}),
                decoration: const InputDecoration(prefixIcon: Icon(Icons.search), hintText: 'جست‌وجو با شهر یا تاریخ (مثلاً ۱۴۰۵/۰۹)'),
              ),
              const SizedBox(height: 12),
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('گزارش بین دو تاریخ'),
                  Row(children: [
                    Expanded(child: OutlinedButton(onPressed: () => pick(true), child: Text(from == null ? 'از تاریخ' : jNum(from!)))),
                    const SizedBox(width: 8),
                    Expanded(child: OutlinedButton(onPressed: () => pick(false), child: Text(to == null ? 'تا تاریخ' : jNum(to!)))),
                  ]),
                  const SizedBox(height: 8),
                  Row(children: [
                    Expanded(child: FilledButton(onPressed: (from == null && to == null) ? null : rangeReport, child: const Text('گرفتن گزارش'))),
                    if (from != null || to != null) TextButton(onPressed: () => setState(() => from = to = null), child: const Text('پاک کردن')),
                  ]),
                ]),
              ),
              const SizedBox(height: 12),
              if (list.isEmpty) const Padding(padding: EdgeInsets.all(30), child: Center(child: Text('فرمی در بایگانی نیست', style: TextStyle(color: kMuted)))),
              for (final f in list)
                Container(
                  margin: const EdgeInsets.only(bottom: 8),
                  decoration: BoxDecoration(color: Colors.white, borderRadius: BorderRadius.circular(14), border: Border.all(color: kLine)),
                  child: ListTile(
                    title: Text(titleFor(f.city, f.stores)),
                    subtitle: Text('${fa(f.stores.length)} فروشگاه · ${jNum(DateTime.parse(f.start))} تا ${f.end == null ? '' : jNum(DateTime.parse(f.end!))}', style: const TextStyle(fontSize: 12)),
                    onTap: () => Navigator.push(context, MaterialPageRoute(builder: (_) => ReportPage(ids: [f.id]))),
                    trailing: IconButton(
                      icon: const Icon(Icons.delete_outline, color: kRed),
                      onPressed: () async {
                        if (await ask(context, 'حذف از بایگانی', 'این فرم برای همیشه حذف شود؟')) {
                          db.forms.removeWhere((e) => e.id == f.id);
                          db.save();
                        }
                      },
                    ),
                  ),
                ),
            ]),
          );
        },
      );
}

// ───────────────────────── مقایسه فروش ─────────────────────────
class ComparePage extends StatefulWidget {
  final bool standalone;
  const ComparePage({super.key, this.standalone = false});
  @override
  State<ComparePage> createState() => _CompareState();
}

class _CompareState extends State<ComparePage> {
  String? city, a, b;

  Map<String, List<Store>> byMonth(String city) {
    final m = <String, List<Store>>{};
    for (final f in db.forms) {
      if (f.city != city) continue;
      for (final s in f.stores) {
        final j = toJ(DateTime.parse(s.date));
        m.putIfAbsent('${j[0]}-${j[1]}', () => []).add(s);
      }
    }
    return m;
  }

  String label(String k) {
    final p = k.split('-');
    return '${kMonths[int.parse(p[1]) - 1]} ${fa(p[0])}';
  }

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final cities = db.cities;
          if (city != null && !cities.contains(city)) city = null;
          city ??= cities.isEmpty ? null : cities.first;
          final months = city == null ? <String, List<Store>>{} : byMonth(city!);
          final keys = months.keys.toList()..sort((x, y) {
            final px = x.split('-'), py = y.split('-');
            return (int.parse(py[0]) * 100 + int.parse(py[1])).compareTo(int.parse(px[0]) * 100 + int.parse(px[1]));
          });
          if (a != null && !keys.contains(a)) a = null;
          if (b != null && !keys.contains(b)) b = null;
          if (keys.isNotEmpty) {
            b ??= keys.first;
            a ??= keys.length > 1 ? keys[1] : keys.first;
          }
          return Scaffold(
            appBar: appBar('مقایسه فروش'),
            body: cities.isEmpty
                ? const Center(child: Text('هنوز داده‌ای ثبت نشده', style: TextStyle(color: kMuted)))
                : ListView(padding: const EdgeInsets.all(18), children: [
                    Cd(
                      child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                        const Text('شهر', style: TextStyle(color: kMuted, fontSize: 13)),
                        DropdownButton<String>(
                          isExpanded: true,
                          value: city,
                          items: cities.map((e) => DropdownMenuItem(value: e, child: Text(e))).toList(),
                          onChanged: (v) => setState(() {
                            city = v;
                            a = b = null;
                          }),
                        ),
                        Row(children: [
                          Expanded(
                            child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                              const Text('ماه اول', style: TextStyle(color: kMuted, fontSize: 13)),
                              DropdownButton<String>(isExpanded: true, value: a, items: keys.map((k) => DropdownMenuItem(value: k, child: Text(label(k)))).toList(), onChanged: (v) => setState(() => a = v)),
                            ]),
                          ),
                          const SizedBox(width: 12),
                          Expanded(
                            child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                              const Text('ماه دوم', style: TextStyle(color: kMuted, fontSize: 13)),
                              DropdownButton<String>(isExpanded: true, value: b, items: keys.map((k) => DropdownMenuItem(value: k, child: Text(label(k)))).toList(), onChanged: (v) => setState(() => b = v)),
                            ]),
                          ),
                        ]),
                      ]),
                    ),
                    const SizedBox(height: 12),
                    if (a != null && b != null)
                      for (var i = 0; i < db.cats.length; i++) _row(db.cats[i], i, calc(months[a]!, db.cats[i]).avg, calc(months[b]!, db.cats[i]).avg),
                  ]),
          );
        },
      );

  Widget _bar(String t, double? v, List<Color> g) => Padding(
        padding: const EdgeInsets.only(top: 6),
        child: Row(children: [
          SizedBox(width: 92, child: Text('$t ${v == null ? '—' : '${fmtN(v)}٪'}', style: const TextStyle(fontSize: 12))),
          Expanded(
            child: Container(
              height: 10,
              decoration: BoxDecoration(color: const Color(0xFFE6EAE6), borderRadius: BorderRadius.circular(5)),
              alignment: AlignmentDirectional.centerStart,
              child: v == null
                  ? null
                  : FractionallySizedBox(
                      widthFactor: (v / 100).clamp(0.0, 1.0),
                      child: Container(decoration: BoxDecoration(borderRadius: BorderRadius.circular(5), gradient: LinearGradient(begin: Alignment.centerRight, end: Alignment.centerLeft, colors: g))),
                    ),
            ),
          ),
        ]),
      );

  Widget _row(String name, int i, double? x, double? y) {
    String d = '—';
    Color col = kMuted;
    if (x != null && y != null) {
      final dv = y - x;
      if (dv.abs() < 0.05) {
        d = 'بدون تغییر';
      } else if (dv > 0) {
        d = '▲ ${fmtN(dv)}+';
        col = kGreen;
      } else {
        d = '▼ ${fmtN(dv.abs())}−';
        col = kRed;
      }
    }
    return Padding(
      padding: const EdgeInsets.only(bottom: 10),
      child: Cd(
        child: Column(children: [
          Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
            Row(children: [
              Container(width: 10, height: 10, decoration: BoxDecoration(color: palOf(i)[1], shape: BoxShape.circle)),
              const SizedBox(width: 8),
              Text(name, style: const TextStyle(fontWeight: FontWeight.bold)),
            ]),
            Text(d, style: TextStyle(color: col, fontWeight: FontWeight.bold)),
          ]),
          _bar(label(a!), x, const [Color(0xFF3E4C55), Color(0xFFB7C3CA)]),
          _bar(label(b!), y, const [Color(0xFF0B4F4A), Color(0xFF6FD1C8)]),
        ]),
      ),
    );
  }
}

// ───────────────────────── تنظیمات ─────────────────────────
class SettingsPage extends StatefulWidget {
  const SettingsPage({super.key});
  @override
  State<SettingsPage> createState() => _SettingsState();
}

class _SettingsState extends State<SettingsPage> {
  final name = TextEditingController(text: db.name);
  final cur = TextEditingController(), np = TextEditingController(), np2 = TextEditingController();
  final newCat = TextEditingController();

  Future<void> pickPhoto() async {
    try {
      final x = await ImagePicker().pickImage(source: ImageSource.gallery, maxWidth: 800, imageQuality: 85);
      if (x == null) return;
      final dir = await getApplicationDocumentsDirectory();
      final path = '${dir.path}/profile_${DateTime.now().millisecondsSinceEpoch}.jpg';
      await File(x.path).copy(path);
      if (db.photo != null) {
        try {
          await File(db.photo!).delete();
        } catch (_) {}
      }
      db.photo = path;
      db.save();
    } catch (_) {
      if (mounted) toast(context, 'انتخاب عکس انجام نشد');
    }
  }

  Future<void> backup() async {
    try {
      final dir = await getTemporaryDirectory();
      final n = db.now();
      final f = File('${dir.path}/darsad_backup_${iso(n)}.json');
      await f.writeAsString(jsonEncode(db.exportMap()));
      await Share.shareXFiles([XFile(f.path)], text: 'پشتیبان سامانه درصد محصولات');
    } catch (_) {
      if (mounted) toast(context, 'ساخت پشتیبان انجام نشد');
    }
  }

  Future<void> restore() async {
    try {
      final r = await FilePicker.platform.pickFiles(withData: true);
      if (r == null || r.files.isEmpty) return;
      final pf = r.files.first;
      final bytes = pf.bytes ?? (pf.path != null ? await File(pf.path!).readAsBytes() : null);
      if (bytes == null) throw Exception('empty');
      final m = jsonDecode(utf8.decode(bytes)) as Map<String, dynamic>;
      if (m['app'] != 'darsad_mahsulat') throw Exception('bad');
      if (!mounted) return;
      if (!await ask(context, 'بازیابی اطلاعات', 'اطلاعات فعلی با فایل پشتیبان جایگزین می‌شود. ادامه می‌دهید؟')) return;
      db.importMap(m);
      if (mounted) toast(context, 'اطلاعات بازیابی شد');
    } catch (_) {
      if (mounted) toast(context, 'فایل پشتیبان معتبر نیست');
    }
  }

  void changePass() {
    if (cur.text != db.pass) {
      toast(context, 'رمز فعلی اشتباه است');
      return;
    }
    if (np.text.length < 4) {
      toast(context, 'رمز جدید باید حداقل ۴ کاراکتر باشد');
      return;
    }
    if (np.text != np2.text) {
      toast(context, 'تکرار رمز جدید یکی نیست');
      return;
    }
    db.pass = np.text;
    db.save();
    cur.clear();
    np.clear();
    np2.clear();
    toast(context, 'رمز عبور تغییر کرد');
  }

  @override
  Widget build(BuildContext context) => ListenableBuilder(
        listenable: db,
        builder: (c, _) {
          final hasPhoto = db.photo != null && File(db.photo!).existsSync();
          final now = db.now();
          return Scaffold(
            appBar: appBar('تنظیمات'),
            body: ListView(padding: const EdgeInsets.all(18), children: [
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('پروفایل'),
                  Row(children: [
                    CircleAvatar(radius: 36, backgroundColor: kDeep, backgroundImage: hasPhoto ? FileImage(File(db.photo!)) : null, child: hasPhoto ? null : const Icon(Icons.person, color: Colors.white, size: 36)),
                    const SizedBox(width: 14),
                    OutlinedButton.icon(onPressed: pickPhoto, icon: const Icon(Icons.photo_camera_outlined), label: const Text('تغییر عکس')),
                  ]),
                  const SizedBox(height: 12),
                  TextField(controller: name, decoration: const InputDecoration(labelText: 'نام')),
                  const SizedBox(height: 8),
                  FilledButton(
                    onPressed: () {
                      db.name = name.text.trim().isEmpty ? 'کاربر' : name.text.trim();
                      db.save();
                      toast(context, 'نام ذخیره شد');
                    },
                    child: const Text('ذخیره نام'),
                  ),
                ]),
              ),
              const SizedBox(height: 14),
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('تاریخ و زمان'),
                  SwitchListTile(contentPadding: EdgeInsets.zero, title: const Text('تاریخ و زمان خودکار'), value: db.autoClock, onChanged: db.setAuto),
                  const Text('تقویم: شمسی', style: TextStyle(color: kMuted)),
                  const SizedBox(height: 6),
                  Text('اکنون: ${jFull(now)} · ${hm(now)}', style: const TextStyle(fontWeight: FontWeight.bold)),
                  if (!db.autoClock) ...[
                    const SizedBox(height: 8),
                    OutlinedButton(
                      onPressed: () async {
                        final d = await pickJalali(context, now, time: true);
                        if (d != null) db.setManual(d);
                      },
                      child: const Text('تنظیم دستی تاریخ و ساعت'),
                    ),
                  ],
                ]),
              ),
              const SizedBox(height: 14),
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('دسته‌های محصول'),
                  for (var i = 0; i < db.cats.length; i++)
                    ListTile(
                      dense: true,
                      contentPadding: EdgeInsets.zero,
                      leading: Container(width: 12, height: 12, decoration: BoxDecoration(color: palOf(i)[1], shape: BoxShape.circle)),
                      title: Text(db.cats[i]),
                      trailing: IconButton(
                        icon: const Icon(Icons.delete_outline, color: kRed),
                        onPressed: () async {
                          if (await ask(context, 'حذف دسته', '«${db.cats[i]}» از فرم‌های بعدی حذف شود؟ اطلاعات قبلی پاک نمی‌شود.')) {
                            db.cats.removeAt(i);
                            db.save();
                          }
                        },
                      ),
                    ),
                  Row(children: [
                    Expanded(child: TextField(controller: newCat, decoration: const InputDecoration(hintText: 'نام دسته‌ی جدید', isDense: true))),
                    const SizedBox(width: 8),
                    FilledButton(
                      onPressed: () {
                        final t = newCat.text.trim();
                        if (t.isEmpty || db.cats.contains(t)) {
                          toast(context, 'نام دسته خالی یا تکراری است');
                          return;
                        }
                        db.cats.add(t);
                        db.save();
                        newCat.clear();
                      },
                      child: const Text('افزودن'),
                    ),
                  ]),
                ]),
              ),
              const SizedBox(height: 14),
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('رمز عبور'),
                  SwitchListTile(
                    contentPadding: EdgeInsets.zero,
                    title: const Text('ورود با اثرانگشت / چهره'),
                    value: db.bio,
                    onChanged: (v) async {
                      if (v) {
                        final sup = await Bio.supported();
                        if (!mounted) return;
                        if (!sup) {
                          toast(context, 'قفل صفحه یا اثرانگشت/چهره روی گوشی فعال نیست');
                          return;
                        }
                        final ok = await Bio.auth('برای فعال‌سازی، اثرانگشت یا چهره‌ی خود را تأیید کنید');
                        if (!mounted) return;
                        if (!ok) {
                          toast(context, 'تأیید انجام نشد');
                          return;
                        }
                      }
                      db.bio = v;
                      db.save();
                    },
                  ),
                  const SizedBox(height: 8),
                  TextField(controller: cur, obscureText: true, decoration: const InputDecoration(labelText: 'رمز فعلی')),
                  const SizedBox(height: 8),
                  TextField(controller: np, obscureText: true, decoration: const InputDecoration(labelText: 'رمز جدید')),
                  const SizedBox(height: 8),
                  TextField(controller: np2, obscureText: true, decoration: const InputDecoration(labelText: 'تکرار رمز جدید')),
                  const SizedBox(height: 8),
                  FilledButton(onPressed: changePass, child: const Text('ذخیره رمز')),
                ]),
              ),
              const SizedBox(height: 14),
              Cd(
                child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
                  h2('پشتیبان‌گیری و بازیابی'),
                  const Text('اطلاعات روی گوشی ذخیره می‌شود. فایل پشتیبان را جای امنی نگه دارید.', style: TextStyle(color: kMuted, fontSize: 13)),
                  const SizedBox(height: 10),
                  Row(children: [
                    Expanded(child: FilledButton(onPressed: backup, child: const Text('ذخیره پشتیبان'))),
                    const SizedBox(width: 10),
                    Expanded(child: OutlinedButton(onPressed: restore, child: const Text('بازیابی'))),
                  ]),
                ]),
              ),
              const SizedBox(height: 30),
            ]),
          );
        },
      );
}
