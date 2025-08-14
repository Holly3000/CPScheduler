// Cross‑Platform Meeting Finder — Flutter (iOS/Android/macOS/Windows/Linux). Web works with ICS/file import only.
//
// What you get in this single file:
//  • A runnable Flutter UI skeleton (put this in lib/main.dart)
//  • OAuth via flutter_appauth for Google & Microsoft (desktop/mobile)
//  • Free/busy fetchers for Google Calendar (freeBusy.query) and Microsoft Graph (getSchedule)
//  • Logic to merge busy intervals and suggest up to 15 meeting times within a window
//  • ICS generator + share support
//
// Setup (summary):
// 1) Create a Flutter app (Flutter 3.x). Add to pubspec.yaml:
//    dependencies:
//      flutter:
//        sdk: flutter
//      http: ^1.2.2
//      flutter_appauth: ^6.0.4
//      share_plus: ^10.0.2
// 2) Configure OAuth:
//    • GOOGLE: Create OAuth client IDs (iOS/Android/Desktop) with redirect URIs you can register locally, e.g.
//      com.example.app:/oauthredirect
//    • MICROSOFT: Azure App Registration → redirect URIs for iOS/Android/desktop; expose "mobile and desktop" public client.
//    Update the constants below (CLIENT IDs, redirect URIs, tenant authority if needed).
// 3) iOS/Android platform configs (URL schemes) per flutter_appauth docs.
// 4) Run on device/desktop: flutter run -d macos (or windows, ios, android).
//
// Note:
// • On Flutter Web, flutter_appauth is not supported. The app still runs, but only ICS import is available.
// • ICS parsing below handles non‑recurring events. For full recurrence support, integrate a Dart iCalendar package.

import 'dart:async';
import 'dart:convert';
import 'package:flutter/foundation.dart';
import 'package:flutter/material.dart';
import 'package:http/http.dart' as http;
import 'package:flutter_appauth/flutter_appauth.dart';
import 'package:share_plus/share_plus.dart';

void main() => runApp(const MeetingFinderApp());

class MeetingFinderApp extends StatelessWidget {
  const MeetingFinderApp({super.key});
  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'Meeting Finder',
      theme: ThemeData(colorSchemeSeed: Colors.indigo, useMaterial3: true),
      home: const HomePage(),
      debugShowCheckedModeBanner: false,
    );
  }
}

// ====== OAuth configuration (INSERT YOUR VALUES) ======
const String kGoogleClientId = "YOUR_GOOGLE_CLIENT_ID"; // e.g., com.example.app
const String kGoogleRedirectUri = "com.example.app:/oauthredirect"; // must match console
const List<String> kGoogleScopes = <String>[
  'openid',
  'email',
  'profile',
  'https://www.googleapis.com/auth/calendar.readonly',
];

const String kMsAuthority = 'https://login.microsoftonline.com/common';
const String kMsClientId = 'YOUR_MS_PUBLIC_CLIENT_ID'; // Public client (mobile+desktop)
const String kMsRedirectUri = 'msauth.com.example.app://auth'; // platform-registered
const List<String> kMsScopes = <String>[
  'openid',
  'offline_access',
  'User.Read',
  'Calendars.Read',
];

final FlutterAppAuth appAuth = FlutterAppAuth();

// ====== Model ======

enum ProviderType { google, microsoft, ics }

class BusyInterval {
  final DateTime start; // UTC
  final DateTime end;   // UTC
  final String source;
  BusyInterval({required this.start, required this.end, required this.source});
}

class Participant {
  String label;
  ProviderType provider;
  String? email;         // for MS getSchedule; also display
  String? icsText;       // when provider == ics
  // OAuth tokens (just access token for demo; you should store/refresh securely)
  String? accessToken;
  String? idToken;

  Participant({
    required this.label,
    required this.provider,
    this.email,
    this.icsText,
    this.accessToken,
    this.idToken,
  });
}

// ====== Utilities ======

DateTime toUtc(DateTime dt) => dt.isUtc ? dt : dt.toUtc();

List<BusyInterval> mergeBusy(List<BusyInterval> busy) {
  if (busy.isEmpty) return [];
  busy.sort((a, b) => a.start.compareTo(b.start));
  final List<BusyInterval> out = [];
  var cur = BusyInterval(start: busy.first.start, end: busy.first.end, source: 'union');
  for (int i = 1; i < busy.length; i++) {
    final b = busy[i];
    if (b.start.isBefore(cur.end) || b.start.isAtSameMomentAs(cur.end)) {
      if (b.end.isAfter(cur.end)) cur = BusyInterval(start: cur.start, end: b.end, source: 'union');
    } else {
      out.add(cur);
      cur = BusyInterval(start: b.start, end: b.end, source: 'union');
    }
  }
  out.add(cur);
  return out;
}

List<(DateTime, DateTime)> subtractBlocks((DateTime, DateTime) base, List<BusyInterval> blocks) {
  // returns list of free (start,end) within base
  List<(DateTime, DateTime)> free = [base];
  for (final blk in blocks) {
    final DateTime bs = blk.start, be = blk.end;
    final List<(DateTime, DateTime)> next = [];
    for (final f in free) {
      final fs = f.$1, fe = f.$2;
      if (be.isBefore(fs) || bs.isAfter(fe)) {
        next.add((fs, fe));
      } else {
        if (bs.isAfter(fs)) next.add((fs, bs));
        if (be.isBefore(fe)) next.add((be, fe));
      }
    }
    free = next.where((p) => p.$2.isAfter(p.$1)).toList();
    if (free.isEmpty) break;
  }
  return free;
}

DateTime roundUpToStep(DateTime dt, Duration step) {
  final int ms = step.inMilliseconds;
  final int rem = dt.millisecondsSinceEpoch % ms;
  if (rem == 0) return dt;
  return DateTime.fromMillisecondsSinceEpoch(dt.millisecondsSinceEpoch + (ms - rem), isUtc: dt.isUtc);
}

String icsForSlot(DateTime startUtc, DateTime endUtc, {String summary = 'Meeting', String description = ''}) {
  String fmt(DateTime dt) => dt.toUtc().toIso8601String().replaceAll('-', '').replaceAll(':', '').split('.').first + 'Z';
  final uid = DateTime.now().microsecondsSinceEpoch.toString();
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Meeting Finder//EN',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    'UID:$uid@meeting-finder',
    'DTSTAMP:${fmt(DateTime.now().toUtc())}',
    'DTSTART:${fmt(startUtc)}',
    'DTEND:${fmt(endUtc)}',
    'SUMMARY:${summary.replaceAll('\n', ' ')}',
    if (description.isNotEmpty) 'DESCRIPTION:${description.replaceAll('\n', ' ')}',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');
}

// Very simple ICS parser for non-recurring VEVENTs (DTSTART/DTEND). Extend as needed.
List<BusyInterval> parseSimpleIcs(String ics, {required DateTime rangeStartUtc, required DateTime rangeEndUtc, required String source}) {
  final List<BusyInterval> out = [];
  final lines = const LineSplitter().convert(ics);
  DateTime? dtStart; DateTime? dtEnd; bool inEvent = false;
  DateTime? parseDt(String v) {
    // Supports basic forms: 20250101T130000Z or 20250101
    if (v.endsWith('Z')) return DateTime.parse(v).toUtc();
    if (v.length == 8) { // date-only => all-day busy
      final d = DateTime.utc(int.parse(v.substring(0,4)), int.parse(v.substring(4,6)), int.parse(v.substring(6,8)));
      return d;
    }
    // Try parse with timezone-less => treat as UTC for simplicity
    try { return DateTime.parse(v).toUtc(); } catch (_) { return null; }
  }
  for (final raw in lines) {
    final line = raw.trim();
    if (line == 'BEGIN:VEVENT') { inEvent = true; dtStart = null; dtEnd = null; continue; }
    if (line == 'END:VEVENT') {
      if (dtStart != null && dtEnd != null) {
        var s = dtStart!; var e = dtEnd!;
        if (!e.isAfter(s)) e = s.add(const Duration(minutes: 1));
        if (e.isAfter(rangeStartUtc) && s.isBefore(rangeEndUtc)) {
          if (s.isBefore(rangeStartUtc)) s = rangeStartUtc;
          if (e.isAfter(rangeEndUtc)) e = rangeEndUtc;
          out.add(BusyInterval(start: s.toUtc(), end: e.toUtc(), source: source));
        }
      }
      inEvent = false; continue;
    }
    if (!inEvent) continue;
    if (line.startsWith('DTSTART')) {
      // handle DTSTART;VALUE=DATE:YYYYMMDD or DTSTART:YYYYMMDDTHHMMSSZ
      final idx = line.indexOf(':'); if (idx != -1) { dtStart = parseDt(line.substring(idx+1)); }
    } else if (line.startsWith('DTEND')) {
      final idx = line.indexOf(':'); if (idx != -1) { dtEnd = parseDt(line.substring(idx+1)); }
    } else if (line.startsWith('STATUS:CANCELLED')) {
      // skip cancelled
      dtStart = null; dtEnd = null; inEvent = false; continue;
    }
  }
  return out;
}

// ====== Free/Busy fetchers ======

Future<List<BusyInterval>> fetchGoogleFreeBusy({
  required String accessToken,
  required DateTime startUtc,
  required DateTime endUtc,
  String calendarId = 'primary',
  String label = 'Google',
}) async {
  final url = Uri.parse('https://www.googleapis.com/calendar/v3/freeBusy');
  final resp = await http.post(
    url,
    headers: {
      'Authorization': 'Bearer $accessToken',
      'Content-Type': 'application/json',
    },
    body: jsonEncode({
      'timeMin': startUtc.toIso8601String(),
      'timeMax': endUtc.toIso8601String(),
      'items': [ { 'id': calendarId } ],
    }),
  );
  if (resp.statusCode != 200) {
    throw Exception('Google freeBusy failed: ${resp.statusCode} ${resp.body}');
  }
  final data = jsonDecode(resp.body) as Map<String, dynamic>;
  final cal = (data['calendars'] as Map<String, dynamic>)[calendarId] as Map<String, dynamic>;
  final List busy = (cal['busy'] as List? ?? []);
  return busy.map<BusyInterval>((b) => BusyInterval(
    start: DateTime.parse(b['start']).toUtc(),
    end: DateTime.parse(b['end']).toUtc(),
    source: label,
  )).toList();
}

Future<List<BusyInterval>> fetchMicrosoftFreeBusy({
  required String accessToken,
  required String userEmail, // 'me' also works for signed-in user
  required DateTime startUtc,
  required DateTime endUtc,
  int intervalMinutes = 30,
  String label = 'Microsoft',
}) async {
  final url = Uri.parse('https://graph.microsoft.com/v1.0/me/calendar/getSchedule');
  final resp = await http.post(
    url,
    headers: {
      'Authorization': 'Bearer $accessToken',
      'Content-Type': 'application/json',
    },
    body: jsonEncode({
      'schedules': [userEmail],
      'startTime': { 'dateTime': startUtc.toIso8601String(), 'timeZone': 'UTC' },
      'endTime':   { 'dateTime': endUtc.toIso8601String(),   'timeZone': 'UTC' },
      'availabilityViewInterval': intervalMinutes,
    }),
  );
  if (resp.statusCode != 200) {
    throw Exception('MS getSchedule failed: ${resp.statusCode} ${resp.body}');
  }
  final data = jsonDecode(resp.body) as Map<String, dynamic>;
  final List schedules = data['value'] as List? ?? [];
  final List<BusyInterval> out = [];
  for (final s in schedules) {
    final items = s['scheduleItems'] as List? ?? [];
    for (final it in items) {
      final sdt = DateTime.parse(it['start']['dateTime']).toUtc();
      final edt = DateTime.parse(it['end']['dateTime']).toUtc();
      out.add(BusyInterval(start: sdt, end: edt, source: label));
    }
  }
  return out;
}

// ====== UI ======

class HomePage extends StatefulWidget {
  const HomePage({super.key});
  @override
  State<HomePage> createState() => _HomePageState();
}

class _HomePageState extends State<HomePage> {
  final List<Participant> people = [
    Participant(label: 'Person 1', provider: ProviderType.google),
    Participant(label: 'Person 2', provider: ProviderType.microsoft),
    Participant(label: 'Person 3', provider: ProviderType.ics),
  ];

  DateTimeRange window = DateTimeRange(
    start: DateTime.now().toUtc(),
    end: DateTime.now().toUtc().add(const Duration(days: 14)),
  );

  final TextEditingController workStartCtl = TextEditingController(text: '09:00');
  final TextEditingController workEndCtl   = TextEditingController(text: '17:00');
  final TextEditingController durationCtl  = TextEditingController(text: '60');
  final TextEditingController stepCtl      = TextEditingController(text: '15');

  bool includeAllDayBusy = true; // only used for ICS path below
  bool requireAllCalendars = true;

  bool running = false;
  List<(DateTime, DateTime)> suggestions = [];
  String activity = '';

  void log(String msg) => setState(() => activity = (activity.isEmpty ? msg : '$activity\n$msg'));

  void addPerson() {
    if (people.length >= 6) return;
    setState(() {
      people.add(Participant(label: 'Person ${people.length + 1}', provider: ProviderType.google));
    });
  }

  void removePerson(int idx) {
    setState(() { people.removeAt(idx); });
  }

  Future<void> signInGoogle(int idx) async {
    try {
      final result = await appAuth.authorizeAndExchangeCode(
        AuthorizationTokenRequest(
          kGoogleClientId,
          kGoogleRedirectUri,
          scopes: kGoogleScopes,
          serviceConfiguration: const AuthorizationServiceConfiguration(
            authorizationEndpoint: 'https://accounts.google.com/o/oauth2/v2/auth',
            tokenEndpoint: 'https://oauth2.googleapis.com/token',
          ),
          preferEphemeralSession: true,
        ),
      );
      setState(() {
        people[idx].accessToken = result.accessToken;
        people[idx].idToken = result.idToken;
        // For Google freeBusy on 'primary', email is optional; set for display if id token present
        people[idx].email = people[idx].email ?? 'primary';
      });
      log('Google connected for ${people[idx].label}');
    } catch (e) {
      log('Google auth error for ${people[idx].label}: $e');
    }
  }

  Future<void> signInMicrosoft(int idx) async {
    try {
      final result = await appAuth.authorizeAndExchangeCode(
        AuthorizationTokenRequest(
          kMsClientId,
          kMsRedirectUri,
          scopes: kMsScopes,
          serviceConfiguration: const AuthorizationServiceConfiguration(
            authorizationEndpoint: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
            tokenEndpoint: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
          ),
          preferEphemeralSession: true,
        ),
      );
      setState(() {
        people[idx].accessToken = result.accessToken;
        people[idx].idToken = result.idToken;
        people[idx].email = people[idx].email ?? 'me';
      });
      log('Microsoft connected for ${people[idx].label}');
    } catch (e) {
      log('Microsoft auth error for ${people[idx].label}: $e');
    }
  }

  Future<void> runFinder() async {
    if (running) return;
    setState(() { running = true; activity = ''; suggestions = []; });

    try {
      // Parse controls
      final ws = _parseHm(workStartCtl.text) ?? const TimeOfDay(hour: 9, minute: 0);
      final we = _parseHm(workEndCtl.text) ?? const TimeOfDay(hour: 17, minute: 0);
      final durMin = int.tryParse(durationCtl.text) ?? 60;
      final stepMin = int.tryParse(stepCtl.text) ?? 15;
      if (_toMinutes(we) <= _toMinutes(ws)) {
        throw Exception('Working hours end must be after start');
      }

      final DateTime rsUtc = DateTime.utc(window.start.year, window.start.month, window.start.day);
      final DateTime reUtc = DateTime.utc(window.end.year, window.end.month, window.end.day, 23, 59, 59);

      // Load busy blocks per person
      final List<BusyInterval> allBusy = [];
      int errorCount = 0;
      for (final p in people) {
        try {
          log('Loading ${p.label}…');
          if (p.provider == ProviderType.google) {
            if (p.accessToken == null) throw Exception('Not connected to Google');
            final busy = await fetchGoogleFreeBusy(
              accessToken: p.accessToken!,
              startUtc: rsUtc,
              endUtc: reUtc,
              calendarId: 'primary',
              label: p.label,
            );
            allBusy.addAll(busy);
            log(' • ${p.label}: ${busy.length} busy blocks (Google)');
          } else if (p.provider == ProviderType.microsoft) {
            if (p.accessToken == null) throw Exception('Not connected to Microsoft');
            final email = (p.email == null || p.email!.isEmpty) ? 'me' : p.email!;
            final busy = await fetchMicrosoftFreeBusy(
              accessToken: p.accessToken!,
              userEmail: email,
              startUtc: rsUtc,
              endUtc: reUtc,
              intervalMinutes: 30,
              label: p.label,
            );
            allBusy.addAll(busy);
            log(' • ${p.label}: ${busy.length} busy blocks (Microsoft)');
          } else if (p.provider == ProviderType.ics) {
            if (p.icsText == null || p.icsText!.isEmpty) throw Exception('No ICS provided');
            final busy = parseSimpleIcs(p.icsText!, rangeStartUtc: rsUtc, rangeEndUtc: reUtc, source: p.label);
            // Optionally filter out all-day if includeAllDayBusy==false (approx)
            final filtered = includeAllDayBusy ? busy : busy.where((b) => b.end.difference(b.start).inHours < 23).toList();
            allBusy.addAll(filtered);
            log(' • ${p.label}: ${filtered.length} busy blocks (ICS)');
          }
        } catch (e) {
          errorCount += 1;
          log(' ! ${p.label}: $e');
        }
      }

      if (requireAllCalendars && errorCount > 0) {
        log('Aborting: $errorCount calendar(s) failed. Disable "Require all calendars" to continue.');
        return;
      }

      final unionBusy = mergeBusy(allBusy);

      // Build working-day windows per day
      final List<(DateTime, DateTime)> dayWins = [];
      DateTime day = rsUtc;
      while (!day.isAfter(reUtc)) {
        final s = DateTime.utc(day.year, day.month, day.day, ws.hour, ws.minute);
        final e = DateTime.utc(day.year, day.month, day.day, we.hour, we.minute);
        DateTime start = s.isBefore(rsUtc) ? rsUtc : s;
        DateTime end = e.isAfter(reUtc) ? reUtc : e;
        if (end.isAfter(start)) dayWins.add((start, end));
        day = day.add(const Duration(days: 1));
      }

      // Subtract busy blocks from each window and sample suggestions
      final List<(DateTime, DateTime)> out = [];
      final Duration dur = Duration(minutes: durMin);
      final Duration step = Duration(minutes: stepMin);
      for (final w in dayWins) {
        final free = subtractBlocks(w, unionBusy);
        for (final f in free) {
          DateTime cur = roundUpToStep(f.$1, step);
          while (cur.add(dur).isBefore(f.$2) || cur.add(dur).isAtSameMomentAs(f.$2)) {
            out.add((cur, cur.add(dur)));
            if (out.length >= 15) break;
            cur = cur.add(step);
          }
          if (out.length >= 15) break;
        }
        if (out.length >= 15) break;
      }

      setState(() { suggestions = out; });
      log('Found ${out.length} viable slots.');
    } catch (e) {
      log('Error: $e');
    } finally {
      setState(() { running = false; });
    }
  }

  TimeOfDay? _parseHm(String s) {
    final parts = s.split(':');
    if (parts.length != 2) return null;
    final h = int.tryParse(parts[0]);
    final m = int.tryParse(parts[1]);
    if (h == null || m == null) return null;
    return TimeOfDay(hour: h, minute: m);
  }

  int _toMinutes(TimeOfDay t) => t.hour * 60 + t.minute;

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Multi‑Calendar Meeting Finder')),
      body: SafeArea(
        child: Column(
          children: [
            Expanded(
              child: SingleChildScrollView(
                padding: const EdgeInsets.all(16),
                child: Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Row(
                      mainAxisAlignment: MainAxisAlignment.spaceBetween,
                      children: [
                        const Text('Participants', style: TextStyle(fontSize: 20, fontWeight: FontWeight.w600)),
                        FilledButton.icon(
                          onPressed: people.length >= 6 ? null : addPerson,
                          icon: const Icon(Icons.add),
                          label: const Text('Add up to 6'),
                        ),
                      ],
                    ),
                    const SizedBox(height: 12),
                    ...List.generate(people.length, (i) => _personCard(context, i)),
                    const SizedBox(height: 24),
                    const Text('Meeting constraints', style: TextStyle(fontSize: 20, fontWeight: FontWeight.w600)),
                    const SizedBox(height: 12),
                    Wrap(runSpacing: 12, spacing: 12, children: [
                      _dateRangePicker(context),
                      _textBox('Working hours — start (HH:MM)', workStartCtl),
                      _textBox('Working hours — end (HH:MM)', workEndCtl),
                      _textBox('Duration (minutes)', durationCtl),
                      _textBox('Step between suggestions (minutes)', stepCtl),
                      FilterChip(
                        label: const Text('Treat all‑day ICS as busy'),
                        selected: includeAllDayBusy,
                        onSelected: (v) => setState(() => includeAllDayBusy = v),
                      ),
                      FilterChip(
                        label: const Text('Require all calendars'),
                        selected: requireAllCalendars,
                        onSelected: (v) => setState(() => requireAllCalendars = v),
                      ),
                    ]),
                    const SizedBox(height: 16),
                    FilledButton.icon(
                      onPressed: running ? null : runFinder,
                      icon: const Icon(Icons.schedule),
                      label: Text(running ? 'Finding times…' : 'Find times that work'),
                    ),
                    const SizedBox(height: 16),
                    const Text('Activity', style: TextStyle(fontWeight: FontWeight.w600)),
                    const SizedBox(height: 6),
                    Container(
                      width: double.infinity,
                      padding: const EdgeInsets.all(12),
                      decoration: BoxDecoration(
                        color: Colors.grey.shade100,
                        borderRadius: BorderRadius.circular(12),
                        border: Border.all(color: Colors.grey.shade300),
                      ),
                      child: Text(activity.isEmpty ? 'Ready.' : activity, style: const TextStyle(fontFamily: 'monospace', fontSize: 12)),
                    ),
                    const SizedBox(height: 24),
                    const Text('Suggested times (max 15)', style: TextStyle(fontSize: 20, fontWeight: FontWeight.w600)),
                    const SizedBox(height: 12),
                    if (suggestions.isEmpty)
                      Container(
                        width: double.infinity,
                        padding: const EdgeInsets.all(24),
                        decoration: BoxDecoration(
                          color: Colors.white,
                          borderRadius: BorderRadius.circular(12),
                          border: Border.all(color: Colors.grey.shade300, style: BorderStyle.solid),
                        ),
                        child: const Text('No suggestions yet.'),
                      )
                    else
                      Column(
                        children: [
                          for (final s in suggestions)
                            _slotTile(context, s.$1, s.$2),
                        ],
                      ),
                  ],
                ),
              ),
            ),
          ],
        ),
      ),
    );
  }

  Widget _slotTile(BuildContext context, DateTime startUtc, DateTime endUtc) {
    final localStart = startUtc.toLocal();
    final localEnd = endUtc.toLocal();
    final dateStr = '${_wd(localStart.weekday)}, ${_mon(localStart.month)} ${localStart.day}, ${localStart.year}';
    final timeStr = '${_hhmm(localStart)} → ${_hhmm(localEnd)}';
    return Card(
      child: ListTile(
        title: Text('$dateStr — $timeStr'),
        subtitle: Text('UTC ${_hhmm(startUtc)}–${_hhmm(endUtc)}'),
        trailing: Wrap(spacing: 8, children: [
          OutlinedButton(
            onPressed: () async {
              final ics = icsForSlot(startUtc, endUtc, summary: 'Proposed meeting');
              await Share.shareXFiles([
                XFile.fromData(Uint8List.fromList(utf8.encode(ics)),
                  name: 'meeting-${startUtc.toIso8601String()}.ics', mimeType: 'text/calendar')
              ], text: 'Proposed meeting time');
            },
            child: const Text('.ics'),
          ),
          OutlinedButton(
            onPressed: () async {
              await Share.share('${localStart.toLocal()} → ${localEnd.toLocal()}');
            },
            child: const Text('Share'),
          ),
        ]),
      ),
    );
  }

  Widget _dateRangePicker(BuildContext context) {
    return OutlinedButton.icon(
      icon: const Icon(Icons.date_range),
      label: Text('${window.start.toLocal().toString().substring(0, 10)} → ${window.end.toLocal().toString().substring(0, 10)}'),
      onPressed: () async {
        final now = DateTime.now();
        final picked = await showDateRangePicker(
          context: context,
          firstDate: DateTime(now.year - 1),
          lastDate: DateTime(now.year + 2),
          initialDateRange: DateTimeRange(start: window.start.toLocal(), end: window.end.toLocal()),
        );
        if (picked != null) {
          setState(() {
            window = DateTimeRange(start: picked.start.toUtc(), end: picked.end.toUtc());
          });
        }
      },
    );
  }

  Widget _textBox(String label, TextEditingController ctl) {
    return SizedBox(
      width: 260,
      child: TextField(
        controller: ctl,
        decoration: InputDecoration(labelText: label, border: const OutlineInputBorder()),
      ),
    );
  }

  Widget _personCard(BuildContext context, int i) {
    final p = people[i];
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(12),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Row(
              children: [
                Expanded(
                  child: TextField(
                    controller: TextEditingController(text: p.label)
                      ..selection = TextSelection.collapsed(offset: p.label.length),
                    onChanged: (v) => p.label = v,
                    decoration: const InputDecoration(labelText: 'Label', border: OutlineInputBorder()),
                  ),
                ),
                const SizedBox(width: 12),
                DropdownButton<ProviderType>(
                  value: p.provider,
                  items: const [
                    DropdownMenuItem(value: ProviderType.google, child: Text('Google')),
                    DropdownMenuItem(value: ProviderType.microsoft, child: Text('Microsoft')),
                    DropdownMenuItem(value: ProviderType.ics, child: Text('ICS')),
                  ],
                  onChanged: (v) { setState(() { p.provider = v!; }); },
                ),
                const SizedBox(width: 8),
                IconButton(
                  icon: const Icon(Icons.delete_outline),
                  onPressed: () => removePerson(i),
                ),
              ],
            ),
            const SizedBox(height: 8),
            if (p.provider == ProviderType.microsoft)
              Row(children: [
                Expanded(
                  child: TextField(
                    controller: TextEditingController(text: p.email ?? '')
                      ..selection = TextSelection.collapsed(offset: (p.email ?? '').length),
                    onChanged: (v) => p.email = v,
                    decoration: const InputDecoration(labelText: 'Microsoft email (or "me")', border: OutlineInputBorder()),
                  ),
                ),
                const SizedBox(width: 12),
                FilledButton(
                  onPressed: () => signInMicrosoft(i),
                  child: const Text('Sign in Microsoft'),
                ),
              ]),
            if (p.provider == ProviderType.google)
              Row(children: [
                Expanded(
                  child: TextField(
                    controller: TextEditingController(text: p.email ?? 'primary')
                      ..selection = TextSelection.collapsed(offset: (p.email ?? 'primary').length),
                    onChanged: (v) => p.email = v,
                    decoration: const InputDecoration(labelText: 'Google calendar id (primary)', border: OutlineInputBorder()),
                  ),
                ),
                const SizedBox(width: 12),
                FilledButton(
                  onPressed: () => signInGoogle(i),
                  child: const Text('Sign in Google'),
                ),
              ]),
            if (p.provider == ProviderType.ics)
              TextField(
                controller: TextEditingController(text: p.icsText ?? '')
                  ..selection = TextSelection.collapsed(offset: (p.icsText ?? '').length),
                onChanged: (v) => p.icsText = v,
                maxLines: 5,
                decoration: const InputDecoration(
                  labelText: 'Paste ICS text here (bypasses CORS). Non‑recurring supported in this skeleton.',
                  border: OutlineInputBorder(),
                ),
              ),
          ],
        ),
      ),
    );
  }

  String _hhmm(DateTime dt) {
    final h = dt.hour.toString().padLeft(2, '0');
    final m = dt.minute.toString().padLeft(2, '0');
    return '$h:$m';
  }
  String _wd(int w) => const ['Mon','Tue','Wed','Thu','Fri','Sat','Sun'][w-1];
  String _mon(int m) => const ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][m-1];
}
