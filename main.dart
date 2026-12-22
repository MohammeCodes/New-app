// Cool Day Ethiopia - Store Order (stock_dispatch_app)
// Single self-contained file.
// Packages: http, intl, csv (^6.0.0), file_picker, excel, pdf, printing,
//           image_picker, share_plus, path_provider

import 'dart:async';
import 'dart:convert';

import 'package:csv/csv.dart';
import 'package:excel/excel.dart' as xl;
import 'package:file_picker/file_picker.dart';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:http/http.dart' as http;
import 'package:image_picker/image_picker.dart';
import 'package:intl/intl.dart';
import 'package:path_provider/path_provider.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;
import 'package:printing/printing.dart';
import 'package:share_plus/share_plus.dart';
import 'dart:io';

// ============================================================================
// CONSTANTS
// ============================================================================

const String kDb = 'https://moha-cbdcc-default-rtdb.firebaseio.com';
const Color kRed = Color(0xFFD32F2F);
const int kLowStock = 5;

const List<String> kWarehouses = [
  'Furi (Warehouse)',
  'ሩፋኤል መጋዘን',
  'ስልጤ መስጊድ መጋዘን',
  'ሻጎሌ መጋዘን',
  'ቃሊቲ መጋዘን',
  'Yobek shop',
];

const Map<String, String> kDefaultPins = {
  'admin': '1234',
  'sales': '2222',
  'store': '3333',
};

const List<String> kPayments = ['Cash', 'Bank Transfer', 'Credit', 'Cheque'];
const List<String> kOrderStatuses = [
  'Pending',
  'Approved',
  'Rejected',
  'Dispatched',
];

// ============================================================================
// TRANSLATIONS (index 0 = Amharic, index 1 = English)
// ============================================================================

const Map<String, List<String>> _tr = {
  'app_title': ['Cool Day Store Order', 'Cool Day Store Order'],
  'enter_pin': ['ፒን ያስገቡ', 'Enter PIN'],
  'wrong_pin': ['የተሳሳተ ፒን', 'Wrong PIN'],
  'online': ['መስመር ላይ', 'Online'],
  'offline': ['ከመስመር ውጭ', 'Offline'],
  'offline_msg': [
    'ከመስመር ውጭ ነዎት — ለውጡ አልተቀመጠም',
    'You are offline — change not saved'
  ],
  'role_admin': ['አስተዳዳሪ', 'Admin'],
  'role_sales': ['ሽያጭ', 'Sales'],
  'role_store': ['መጋዘን ጠባቂ', 'Warehouse Keeper'],
  'tab_stock': ['ክምችት', 'Stock'],
  'tab_new_order': ['አዲስ ትዕዛዝ', 'New Order'],
  'tab_orders': ['ትዕዛዞች', 'Orders'],
  'tab_dispatch': ['የመላኪያ ዝርዝር', 'Dispatch Queue'],
  'tab_dashboard': ['ዳሽቦርድ', 'Dashboard'],
  'tab_settings': ['ቅንብሮች', 'Settings'],
  'search': ['በስም፣ P.N ወይም ብራንድ ፈልግ...', 'Search name, P.N or brand...'],
  'all': ['ሁሉም', 'All'],
  'In Stock': ['በክምችት አለ', 'In Stock'],
  'Low Stock Alert': ['ዝቅተኛ ክምችት', 'Low Stock'],
  'Out of Stock': ['አልቋል', 'Out of Stock'],
  'remaining': ['ቀሪ', 'Qty'],
  'price': ['ዋጋ', 'Price'],
  'purchase_price': ['የግዢ ዋጋ (Optional)', 'Purchase Price (Optional)'],
  'selling_price': ['የመሸጫ ዋጋ (Optional)', 'Selling Price (Optional)'],
  'location': ['ቦታ / መደርደሪያ (ለምሳሌ G6)', 'Location (e.g. G6)'],
  'supplier': ['አቅራቢ (Supplier)', 'Supplier'],
  'warehouse': ['መጋዘን', 'Warehouse'],
  'stock_in': ['ክምችት ጨምር', 'Stock In'],
  'delete': ['ሰርዝ', 'Delete'],
  'add_product': ['ምርት ጨምር', 'Add Product'],
  'add_and_back': ['ጨምር እና ተመለስ', 'Add and go back'],
  'item_image': ['የዕቃ ፎቶ', 'Item image'],
  'camera': ['ካሜራ', 'Camera'],
  'gallery': ['ጋለሪ', 'Gallery'],
  'remove_photo': ['ፎቶ አጥፋ', 'Remove photo'],
  'show_all_opt': ['ሁሉንም አሳይ (Optional)', 'show all (Optional)'],
  'hide_opt': ['ደብቅ', 'Hide optional'],
  'item_name': ['የዕቃ ስም', 'Item name'],
  'part_no': ['የዕቃ ቁጥር (Part No)', 'Part No'],
  'barcode': ['ባርኮድ (Barcode)', 'Barcode'],
  'brand': ['ብራንድ (Brand)', 'Brand'],
  'opening_qty': ['ብዛት (Quantity)', 'Quantity'],
  'qty': ['ብዛት', 'Quantity'],
  'save': ['አስቀምጥ', 'Save'],
  'saved': ['ተቀምጧል', 'Saved'],
  'cancel': ['ተወው', 'Cancel'],
  'close': ['ዝጋ', 'Close'],
  'confirm_delete': ['እርግጠኛ ነዎት መሰረዝ ይፈልጋሉ?', 'Delete permanently?'],
  'etb': ['ETB', 'ETB'],
  'select_item': ['ምርት ይምረጡ', 'Select Item'],
  'unit_price': ['የአንዱ ዋጋ', 'Unit Price'],
  'total_amount': ['ጠቅላላ መጠን', 'Total Amount'],
  'payment': ['የክፍያ ሁኔታ', 'Payment Status'],
  'Cash': ['ጥሬ ገንዘብ', 'Cash'],
  'Bank Transfer': ['ባንክ ትራንስፈር', 'Bank Transfer'],
  'Credit': ['ዱቤ', 'Credit'],
  'Cheque': ['ቼክ', 'Cheque'],
  'customer_name': ['የደንበኛ ስም', 'Customer Name'],
  'customer': ['ደንበኛ', 'Customer'],
  'phone': ['ስልክ ቁጥር', 'Phone Number'],
  'signature': ['ዲጂታል ፊርማ (ሙሉ ስም)', 'Digital Signature (full name)'],
  'submit_order': ['ትዕዛዝ ላክ', 'Submit Order'],
  'qty_exceeds': ['ብዛቱ ከቀሪው ክምችት ይበልጣል', 'Quantity exceeds remaining stock'],
  'required': ['ያስፈልጋል', 'Required'],
  'invalid_number': ['ትክክለኛ ቁጥር ያስገቡ', 'Invalid number'],
  'order_saved': ['ትዕዛዝ ተልኳል', 'Order submitted'],
  'no_items': ['ምንም አልተገኘም', 'Nothing found'],
  'no_orders': ['ትዕዛዝ የለም', 'No orders'],
  'dispatch_empty': ['የሚላክ ትዕዛዝ የለም', 'No orders waiting'],
  'no_stock_for_order': ['ለትዕዛዝ የሚሆን ክምችት የለም', 'No in-stock items'],
  'Pending': ['በመጠባበቅ ላይ', 'Pending'],
  'Approved': ['ጸድቋል', 'Approved'],
  'Rejected': ['ውድቅ ተደርጓል', 'Rejected'],
  'Dispatched': ['ተልኳል', 'Dispatched'],
  'approve': ['አጽድቅ', 'Approve'],
  'reject': ['ውድቅ አድርግ', 'Reject'],
  'mark_dispatched': ['እንደተላከ ምልክት አድርግ', 'Mark Dispatched'],
  'insufficient': ['ለመላክ በቂ ክምችት የለም', 'Not enough stock'],
  'kpi_sales': ['ጠቅላላ የተላከ ሽያጭ', 'Total Dispatched Sales'],
  'kpi_orders': ['ጠቅላላ ትዕዛዞች', 'Total Orders'],
  'kpi_items': ['የምርት ብዛት', 'Stock Items'],
  'kpi_low': ['ዝቅተኛ ክምችት', 'Low Stock Alerts'],
  'low_list': ['እያለቁ ያሉ ምርቶች', 'Items running low'],
  'report': ['ሪፖርት', 'Report'],
  'from_date': ['ከቀን', 'From Date'],
  'to_date': ['እስከ ቀን', 'To Date'],
  'generate': ['ሪፖርት አውጣ', 'Generate'],
  'bad_range': ['የመጨረሻ ቀን ከመጀመሪያ ቀን በፊት ነው', 'Invalid date range'],
  'copy_summary': ['ማጠቃለያ ቅዳ', 'Copy Report Summary'],
  'export_pdf': ['PDF ሪፖርት አውጣ', 'Export PDF Report'],
  'export_excel': ['Excel ሪፖርት (.xlsx)', 'Export Excel (.xlsx)'],
  'history': ['ታሪክ', 'History'],
  'item_history': ['የዕቃ እንቅስቃሴ ታሪክ', 'Item History'],
  'no_history': ['ለዚህ ዕቃ ገና ትዕዛዝ የለም', 'No orders yet for this item'],
  'opening_stock': ['መነሻ', 'Opening'],
  'stock_in_total': ['የገባ', 'In'],
  'stock_out_total': ['የወጣ', 'Out'],
  'copied': ['ተቀድቷል', 'Copied to clipboard'],
  'total_dispatched': ['ጠቅላላ የተላከ ዋጋ', 'Total Dispatched Value'],
  'orders_count': ['የትዕዛዝ ብዛት', 'Orders'],
  'period': ['ጊዜ', 'Period'],
  'bulk_import': ['በጅምላ አስገባ (Excel/CSV)', 'Bulk Import (Excel/CSV)'],
  'pick_file': ['Excel / CSV ፋይል ምረጥ', 'Pick Excel / CSV File'],
  'or_paste': ['ወይም CSV ጽሁፍ ለጥፍ', 'Or paste CSV text'],
  'csv_hint': [
    'ቅርጸት: Name, PartNo, Brand, Warehouse, Qty, PurchasePrice, SellingPrice, Location',
    'Format: Name, PartNo, Brand, Warehouse, Qty, PurchasePrice, SellingPrice, Location'
  ],
  'paste': ['ከክሊፕቦርድ ለጥፍ', 'Paste from clipboard'],
  'import_btn': ['አስገባ', 'Import'],
  'imported': ['የገቡ ምርቶች', 'Imported items'],
  'import_fail': ['ፋይሉን ማንበብ አልተቻለም', 'Could not import file'],
  'change_pins': ['ፒን ቀይር', 'Change PINs'],
  'new_pin': ['አዲስ ፒን (4 አሃዝ)', 'New PIN (4 digits)'],
  'pin_saved': ['ፒን ተቀምጧል', 'PIN saved'],
  'pin_len': ['ፒን 4 አሃዝ መሆን አለበት', 'PIN must be 4 digits'],
  'logout': ['ውጣ', 'Logout'],
  'theme': ['ገጽታ ቀይር', 'Switch theme'],
  'refresh': ['አድስ', 'Refresh'],
  'created_by': ['በ', 'By'],
  'status': ['ሁኔታ', 'Status'],
  'date': ['ቀን', 'Date'],
};

// ============================================================================
// HELPERS
// ============================================================================

double _num(dynamic v) {
  if (v is num) return v.toDouble();
  return double.tryParse('${v ?? ''}'.replaceAll(',', '').trim()) ?? 0;
}

int _int(dynamic v) => _num(v).round();
String _str(dynamic v) => v == null ? '' : v.toString();

final NumberFormat _moneyFmt = NumberFormat('#,##0.##');
String fmtMoney(double v) => _moneyFmt.format(v);

String statusFor(int remaining) {
  if (remaining <= 0) return 'Out of Stock';
  if (remaining <= kLowStock) return 'Low Stock Alert';
  return 'In Stock';
}

Color stockColor(String s) {
  switch (s) {
    case 'In Stock':
      return const Color(0xFF2E7D32);
    case 'Low Stock Alert':
      return const Color(0xFFEF6C00);
    default:
      return const Color(0xFFC62828);
  }
}

Color orderColor(String s) {
  switch (s) {
    case 'Approved':
      return const Color(0xFF1565C0);
    case 'Rejected':
      return const Color(0xFFC62828);
    case 'Dispatched':
      return const Color(0xFF2E7D32);
    default:
      return const Color(0xFFEF6C00);
  }
}

List<MapEntry<String, Map>> _entries(dynamic d) {
  final out = <MapEntry<String, Map>>[];
  if (d is Map) {
    d.forEach((k, v) {
      if (v is Map) out.add(MapEntry(k.toString(), v));
    });
  } else if (d is List) {
    for (var i = 0; i < d.length; i++) {
      final v = d[i];
      if (v is Map) out.add(MapEntry(i.toString(), v));
    }
  }
  return out;
}

void toast(BuildContext c, String m) {
  final messenger = ScaffoldMessenger.of(c);
  messenger.hideCurrentSnackBar();
  messenger.showSnackBar(SnackBar(content: Text(m)));
}

Color muted(BuildContext c) =>
    Theme.of(c).colorScheme.onSurface.withValues(alpha: 0.55);

// ============================================================================
// MODELS
// ============================================================================

class StockItem {
  StockItem({
    required this.id,
    required this.name,
    this.partNo = '',
    this.barcode = '',
    this.brand = '',
    this.supplier = '',
    required this.warehouse,
    this.opening = 0,
    this.stockIn = 0,
    this.stockOut = 0,
    this.purchase = 0,
    this.selling = 0,
    this.location = '',
    this.photoB64 = '',
  });

  String id;
  String name;
  String partNo;
  String barcode;
  String brand;
  String supplier;
  String warehouse;
  String location;
  String photoB64;
  int opening;
  int stockIn;
  int stockOut;
  double purchase;
  double selling;

  int get remaining => opening + stockIn - stockOut;
  String get status => statusFor(remaining);

  factory StockItem.fromMap(String id, Map m) => StockItem(
        id: id,
        name: _str(m['name']),
        partNo: _str(m['part_no']),
        barcode: _str(m['barcode']),
        brand: _str(m['brand']),
        supplier: _str(m['supplier']),
        warehouse: _str(m['warehouse']).isEmpty
            ? kWarehouses.first
            : _str(m['warehouse']),
        opening: _int(m['opening_stock']),
        stockIn: _int(m['stock_in']),
        stockOut: _int(m['stock_out']),
        purchase: _num(m['purchase_price']),
        selling: _num(m['selling_price']),
        location: _str(m['location']),
        photoB64: _str(m['photo_b64']),
      );

  Map<String, dynamic> toMap() => {
        'name': name,
        'part_no': partNo,
        'barcode': barcode,
        'brand': brand,
        'supplier': supplier,
        'warehouse': warehouse,
        'opening_stock': opening,
        'stock_in': stockIn,
        'stock_out': stockOut,
        'remaining_stock': remaining,
        'stock_status': status,
        'purchase_price': purchase,
        'selling_price': selling,
        'location': location,
        'photo_b64': photoB64,
      };

  Map<String, dynamic> stockPatch() => {
        'stock_in': stockIn,
        'stock_out': stockOut,
        'remaining_stock': remaining,
        'stock_status': status,
      };
}

class OrderRec {
  OrderRec({
    required this.id,
    required this.itemId,
    required this.itemName,
    required this.warehouse,
    required this.qty,
    required this.unitPrice,
    required this.total,
    required this.payment,
    required this.customer,
    required this.phone,
    required this.signature,
    required this.status,
    required this.createdAt,
    required this.createdBy,
  });

  String id;
  String itemId;
  String itemName;
  String warehouse;
  int qty;
  double unitPrice;
  double total;
  String payment;
  String customer;
  String phone;
  String signature;
  String status;
  DateTime createdAt;
  String createdBy;

  factory OrderRec.fromMap(String id, Map m) => OrderRec(
        id: id,
        itemId: _str(m['item_id']),
        itemName: _str(m['item_name']),
        warehouse: _str(m['warehouse']),
        qty: _int(m['quantity']),
        unitPrice: _num(m['unit_price']),
        total: _num(m['total']),
        payment: _str(m['payment']),
        customer: _str(m['customer_name']),
        phone: _str(m['phone']),
        signature: _str(m['signature']),
        status: _str(m['status']).isEmpty ? 'Pending' : _str(m['status']),
        createdAt: (DateTime.tryParse(_str(m['created_at'])) ??
                DateTime.fromMillisecondsSinceEpoch(0))
            .toLocal(),
        createdBy: _str(m['created_by']),
      );

  Map<String, dynamic> toMap() => {
        'item_id': itemId,
        'item_name': itemName,
        'warehouse': warehouse,
        'quantity': qty,
        'unit_price': unitPrice,
        'total': total,
        'payment': payment,
        'customer_name': customer,
        'phone': phone,
        'signature': signature,
        'status': status,
        'created_at': createdAt.toUtc().toIso8601String(),
        'created_by': createdBy,
      };
}

List<StockItem> _seedItems() => [
      StockItem(
          id: '',
          name: 'r410 13.6kg SWK',
          partNo: 'R410A-13.6',
          brand: 'SWK',
          warehouse: 'Furi (Warehouse)',
          opening: 40,
          purchase: 13500,
          selling: 16000,
          location: 'Rack A1'),
      StockItem(
          id: '',
          name: 'heater 1250w',
          partNo: 'HT-1250',
          brand: 'Generic',
          warehouse: 'ሩፋኤል መጋዘን',
          opening: 60,
          purchase: 650,
          selling: 850,
          location: 'Shelf B2'),
      StockItem(
          id: '',
          name: 'Dumper NCT 2212ck 1.5 Hp',
          partNo: 'NCT-2212CK',
          brand: 'NCT',
          warehouse: 'ስልጤ መስጊድ መጋዘን',
          opening: 12,
          purchase: 9500,
          selling: 12000,
          location: 'Floor C1'),
      StockItem(
          id: '',
          name: 'r134 13.6kg sakthi',
          partNo: 'R134A-13.6',
          brand: 'Sakthi',
          warehouse: 'ሻጎሌ መጋዘን',
          opening: 30,
          purchase: 12500,
          selling: 15000,
          location: 'Rack A2'),
      StockItem(
          id: '',
          name: 'Euro Varnish 1Litter',
          partNo: 'EV-1L',
          brand: 'Euro',
          warehouse: 'ቃሊቲ መጋዘን',
          opening: 100,
          purchase: 380,
          selling: 520,
          location: 'Shelf D1'),
      StockItem(
          id: '',
          name: 'Compressor Bitzer 4EES-6Y',
          partNo: '4EES-6Y',
          brand: 'Bitzer',
          warehouse: 'Yobek shop',
          opening: 3,
          purchase: 185000,
          selling: 225000,
          location: 'Cage E1'),
      StockItem(
          id: '',
          name: 'Cold Room Evaporator DD-40',
          partNo: 'DD-40',
          brand: 'Generic',
          warehouse: 'Furi (Warehouse)',
          opening: 5,
          purchase: 42000,
          selling: 52000,
          location: 'Rack F1'),
    ];

// ============================================================================
// APP STATE (Firebase RTDB REST + Instant Local Auth)
// ============================================================================

class AppState extends ChangeNotifier {
  String lang = 'am';
  bool dark = false;
  String? role;
  bool online = true;
  bool loading = false;

  List<StockItem> stock = [];
  List<OrderRec> orders = [];
  Map<String, String> pins = Map<String, String>.of(kDefaultPins);

  Timer? _timer;
  bool _refreshing = false;
  bool _seeding = false;

  static const Duration _timeout = Duration(seconds: 15);

  String t(String key) {
    final v = _tr[key];
    if (v == null) return key;
    return lang == 'am' ? v[0] : v[1];
  }

  void toggleLang() {
    lang = lang == 'am' ? 'en' : 'am';
    notifyListeners();
  }

  void toggleTheme() {
    dark = !dark;
    notifyListeners();
  }

  double get dispatchedTotal => orders
      .where((o) => o.status == 'Dispatched')
      .fold<double>(0, (s, o) => s + o.total);

  List<StockItem> get lowItems =>
      stock.where((s) => s.remaining <= kLowStock).toList();

  void _setOnline(bool v) {
    if (online != v) {
      online = v;
      notifyListeners();
    }
  }

  Future<http.Response> _raw(String method, Uri uri, String? body) {
    const headers = {'Content-Type': 'application/json'};
    switch (method) {
      case 'PUT':
        return http.put(uri, headers: headers, body: body);
      case 'PATCH':
        return http.patch(uri, headers: headers, body: body);
      case 'POST':
        return http.post(uri, headers: headers, body: body);
      case 'DELETE':
        return http.delete(uri);
      default:
        return http.get(uri);
    }
  }

  Future<dynamic> _call(String method, String path, [Object? body]) async {
    final uri = Uri.parse('$kDb$path');
    http.Response r;
    try {
      r = await _raw(method, uri, body == null ? null : jsonEncode(body))
          .timeout(_timeout);
    } catch (_) {
      _setOnline(false);
      rethrow;
    }
    if (r.statusCode < 200 || r.statusCode >= 300) {
      _setOnline(false);
      throw Exception('HTTP ${r.statusCode}');
    }
    _setOnline(true);
    if (r.body.isEmpty) return null;
    return jsonDecode(r.body);
  }

  List<StockItem> _parseStock(dynamic d) {
    final out = <StockItem>[];
    for (final e in _entries(d)) {
      out.add(StockItem.fromMap(e.key, e.value));
    }
    out.sort((a, b) => a.name.toLowerCase().compareTo(b.name.toLowerCase()));
    return out;
  }

  List<OrderRec> _parseOrders(dynamic d) {
    final out = <OrderRec>[];
    for (final e in _entries(d)) {
      out.add(OrderRec.fromMap(e.key, e.value));
    }
    out.sort((a, b) => b.createdAt.compareTo(a.createdAt));
    return out;
  }

  void _applyPins(dynamic p) {
    if (p is Map) {
      for (final r in kDefaultPins.keys) {
        final v = _str(p[r]);
        pins[r] = v.isEmpty ? kDefaultPins[r]! : v;
      }
    }
  }

  Future<void> refresh({bool silent = false}) async {
    if (_refreshing) return;
    _refreshing = true;
    if (!silent) {
      loading = true;
      notifyListeners();
    }
    try {
      final results = await Future.wait([
        _call('GET', '/stock.json'),
        _call('GET', '/orders.json'),
        _call('GET', '/pins.json'),
      ]);
      final s = results[0];
      final o = results[1];
      final p = results[2];
      if (s == null) {
        await _seedStock();
      } else {
        stock = _parseStock(s);
      }
      orders = _parseOrders(o);
      if (p == null) {
        await _call('PUT', '/pins.json', kDefaultPins);
      } else {
        _applyPins(p);
      }
    } catch (_) {
      // handled
    } finally {
      _refreshing = false;
      loading = false;
      notifyListeners();
    }
  }

  Future<void> _seedStock() async {
    if (_seeding) return;
    _seeding = true;
    try {
      final data = <String, dynamic>{};
      final items = _seedItems();
      for (var i = 0; i < items.length; i++) {
        data['seed_${i + 1}'] = items[i].toMap();
      }
      await _call('PATCH', '/stock.json', data);
      stock = _parseStock(data);
    } finally {
      _seeding = false;
    }
  }

  void _startTimer() {
    _timer?.cancel();
    _timer = Timer.periodic(
        const Duration(seconds: 25), (_) => refresh(silent: true));
  }

  /// INSTANT 0ms login against local cached/default PINs.
  /// Firebase sync happens in the background right after entering Home.
  bool loginInstant(String pin) {
    for (final r in const ['admin', 'sales', 'store']) {
      if (pins[r] == pin) {
        role = r;
        notifyListeners();
        unawaited(refresh(silent: false));
        _startTimer();
        return true;
      }
    }
    return false;
  }

  void logout() {
    _timer?.cancel();
    role = null;
    notifyListeners();
  }

  Future<String?> changePin(String r, String pin) async {
    try {
      await _call('PATCH', '/pins.json', {r: pin});
      pins[r] = pin;
      notifyListeners();
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<StockItem?> _fresh(String id) async {
    final m = await _call('GET', '/stock/$id.json');
    return m is Map ? StockItem.fromMap(id, m) : null;
  }

  Future<String?> addProduct(StockItem item) async {
    try {
      await _call('POST', '/stock.json', item.toMap());
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> addStockIn(StockItem item, int qty) async {
    try {
      final fresh = await _fresh(item.id) ?? item;
      fresh.stockIn += qty;
      await _call('PATCH', '/stock/${item.id}.json', fresh.stockPatch());
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> deleteItem(StockItem item) async {
    try {
      await _call('DELETE', '/stock/${item.id}.json');
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> submitOrder(OrderRec o) async {
    try {
      await _call('POST', '/orders.json', o.toMap());
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> setOrderStatus(OrderRec o, String newStatus) async {
    if (o.status == newStatus) return null;
    try {
      final wasDispatched = o.status == 'Dispatched';
      final willDispatch = newStatus == 'Dispatched';
      if (wasDispatched != willDispatch) {
        final item = await _fresh(o.itemId);
        if (item != null) {
          if (willDispatch) {
            if (item.remaining < o.qty) return 'insufficient';
            item.stockOut += o.qty;
          } else {
            final v = item.stockOut - o.qty;
            item.stockOut = v < 0 ? 0 : v;
          }
          await _call('PATCH', '/stock/${item.id}.json', item.stockPatch());
        }
      }
      await _call('PATCH', '/orders/${o.id}.json', {'status': newStatus});
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> deleteOrder(OrderRec o) async {
    try {
      if (o.status == 'Dispatched') {
        final item = await _fresh(o.itemId);
        if (item != null) {
          final v = item.stockOut - o.qty;
          item.stockOut = v < 0 ? 0 : v;
          await _call('PATCH', '/stock/${item.id}.json', item.stockPatch());
        }
      }
      await _call('DELETE', '/orders/${o.id}.json');
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<int> bulkImportRows(List<List<String>> rows) async {
    final payload = <String, dynamic>{};
    final stamp = DateTime.now().millisecondsSinceEpoch;
    var n = 0;
    for (final raw in rows) {
      final row = raw.map((e) => e.trim()).toList();
      String col(int i) => i < row.length ? row[i] : '';
      if (row.length < 5 || col(0).isEmpty) continue;
      final qtyNum = double.tryParse(col(4).replaceAll(',', ''));
      if (qtyNum == null) continue; // skip header row
      var wh = col(3);
      for (final w in kWarehouses) {
        if (w.toLowerCase() == wh.toLowerCase()) wh = w;
      }
      if (wh.isEmpty) wh = kWarehouses.first;
      final item = StockItem(
        id: '',
        name: col(0),
        partNo: col(1),
        brand: col(2),
        warehouse: wh,
        opening: qtyNum.round(),
        purchase: _num(col(5)),
        selling: _num(col(6)),
        location: col(7),
      );
      n++;
      payload['imp_${stamp}_$n'] = item.toMap();
    }
    if (n == 0) return 0;
    await _call('PATCH', '/stock.json', payload);
    await refresh(silent: true);
    return n;
  }

  Future<int> bulkImportCsv(String rawCsv) async {
    final text = rawCsv.replaceAll('\r\n', '\n').replaceAll('\r', '\n').trim();
    if (text.isEmpty) return 0;
    final rows = const CsvToListConverter(eol: '\n', shouldParseNumbers: false)
        .convert(text)
        .map((r) => r.map((e) => e.toString()).toList())
        .toList();
    return bulkImportRows(rows);
  }

  Future<int> bulkImportExcelBytes(Uint8List bytes) async {
    final workbook = xl.Excel.decodeBytes(bytes);
    if (workbook.tables.isEmpty) return 0;
    final firstSheet = workbook.tables.values.first;
    final rows = <List<String>>[];
    for (final row in firstSheet.rows) {
      rows.add(row.map((cell) => cell?.value?.toString() ?? '').toList());
    }
    return bulkImportRows(rows);
  }

  @override
  void dispose() {
    _timer?.cancel();
    super.dispose();
  }
}

class AppScope extends InheritedNotifier<AppState> {
  const AppScope({super.key, required AppState state, required super.child})
      : super(notifier: state);

  static AppState of(BuildContext context) =>
      context.dependOnInheritedWidgetOfExactType<AppScope>()!.notifier!;
}

// ============================================================================
// PDF & EXCEL GENERATORS (Cool Day Logo + NotoSansEthiopic)
// ============================================================================

Future<pw.ThemeData> _pdfTheme() async {
  try {
    final fontData =
        await rootBundle.load('assets/fonts/NotoSansEthiopic-Regular.ttf');
    final ttf = pw.Font.ttf(fontData);
    return pw.ThemeData.withFont(
      base: pw.Font.helvetica(),
      bold: pw.Font.helveticaBold(),
      fontFallback: [ttf],
    );
  } catch (_) {
    return pw.ThemeData.base();
  }
}
Future<pw.MemoryImage?> _pdfLogo() async {
  try {
    final bytes = await rootBundle.load('assets/icon.png');
    return pw.MemoryImage(bytes.buffer.asUint8List());
  } catch (_) {
    return null;
  }
}
Future<void> exportOrdersPdf({
  required AppState app,
  required List<OrderRec> orders,
  required DateTime from,
  required DateTime to,
}) async {
  final doc = pw.Document(theme: await _pdfTheme());
  final logo = await _pdfLogo();
  final df = DateFormat('yyyy-MM-dd');
  final dtf = DateFormat('yyyy-MM-dd HH:mm');
  final dispatched = orders.where((o) => o.status == 'Dispatched').toList();
  final total = dispatched.fold<double>(0, (s, o) => s + o.total);

  doc.addPage(
    pw.MultiPage(
      pageFormat: PdfPageFormat.a4,
      margin: const pw.EdgeInsets.all(24),
      footer: (ctx) => pw.Container(
        padding: const pw.EdgeInsets.only(top: 8),
        decoration: const pw.BoxDecoration(
            border: pw.Border(top: pw.BorderSide(color: PdfColors.grey300))),
        child: pw.Row(
          mainAxisAlignment: pw.MainAxisAlignment.spaceBetween,
          children: [
            pw.Text('Designed by Mohammed Ahmed',
                style: const pw.TextStyle(
                    fontSize: 9, color: PdfColors.grey600)),
            pw.Text('Page ${ctx.pageNumber} / ${ctx.pagesCount}',
                style: const pw.TextStyle(
                    fontSize: 9, color: PdfColors.grey600)),
          ],
        ),
      ),
      build: (ctx) => [
        pw.Row(
          crossAxisAlignment: pw.CrossAxisAlignment.center,
          children: [
            if (logo != null)
              pw.Container(
                  width: 56,
                  height: 56,
                  margin: const pw.EdgeInsets.only(right: 12),
                  child: pw.Image(logo)),
            pw.Column(
              crossAxisAlignment: pw.CrossAxisAlignment.start,
              children: [
                pw.Text('COOL DAY',
                    style: pw.TextStyle(
                        fontSize: 22,
                        fontWeight: pw.FontWeight.bold,
                        color: PdfColor.fromHex('#D32F2F'))),
                pw.Text('Cool Day Store Order — Report / የክምችትና ትዕዛዝ ሪፖርት',
                    style: const pw.TextStyle(fontSize: 11)),
                pw.Text(
                    'Period: ${df.format(from)} -> ${df.format(to)}  |  Generated: ${dtf.format(DateTime.now())}',
                    style: const pw.TextStyle(
                        fontSize: 9, color: PdfColors.grey700)),
              ],
            ),
          ],
        ),
        pw.SizedBox(height: 14),
        pw.Container(
          padding: const pw.EdgeInsets.all(10),
          decoration: pw.BoxDecoration(
            color: PdfColor.fromHex('#FDECEA'),
            borderRadius: pw.BorderRadius.circular(6),
            border: pw.Border.all(color: PdfColor.fromHex('#D32F2F')),
          ),
          child: pw.Row(
            mainAxisAlignment: pw.MainAxisAlignment.spaceAround,
            children: [
              pw.Text('Total Orders: ${orders.length}',
                  style: pw.TextStyle(
                      fontSize: 11, fontWeight: pw.FontWeight.bold)),
              pw.Text('Dispatched: ${dispatched.length}',
                  style: pw.TextStyle(
                      fontSize: 11, fontWeight: pw.FontWeight.bold)),
              pw.Text('Total Value: ${fmtMoney(total)} ETB',
                  style: pw.TextStyle(
                      fontSize: 12,
                      fontWeight: pw.FontWeight.bold,
                      color: PdfColor.fromHex('#D32F2F'))),
            ],
          ),
        ),
        pw.SizedBox(height: 14),
        pw.TableHelper.fromTextArray(
          headerDecoration:
              pw.BoxDecoration(color: PdfColor.fromHex('#D32F2F')),
          headerStyle: pw.TextStyle(
              color: PdfColors.white,
              fontSize: 9,
              fontWeight: pw.FontWeight.bold),
          cellStyle: const pw.TextStyle(fontSize: 8.5),
          headers: [
            '#',
            'Item',
            'Qty',
            'Customer',
            'Payment',
            'Status',
            'Total (ETB)',
            'Date'
          ],
          data: [
            for (var i = 0; i < orders.length; i++)
              [
                '${i + 1}',
                orders[i].itemName,
                '${orders[i].qty}',
                '${orders[i].customer}\n${orders[i].phone}',
                orders[i].payment,
                orders[i].status,
                fmtMoney(orders[i].total),
                df.format(orders[i].createdAt),
              ],
          ],
        ),
      ],
    ),
  );

  final bytes = await doc.save();
  await Printing.sharePdf(
      bytes: bytes, filename: 'CoolDay_Report_${df.format(DateTime.now())}.pdf');
}

Future<void> exportSingleItemPdf(StockItem item, List<OrderRec> history) async {
  final doc = pw.Document(theme: await _pdfTheme());
  final logo = await _pdfLogo();
  final dtf = DateFormat('yyyy-MM-dd HH:mm');

  doc.addPage(
    pw.MultiPage(
      pageFormat: PdfPageFormat.a4,
      margin: const pw.EdgeInsets.all(24),
      footer: (ctx) => pw.Container(
        padding: const pw.EdgeInsets.only(top: 8),
        decoration: const pw.BoxDecoration(
            border: pw.Border(top: pw.BorderSide(color: PdfColors.grey300))),
        child: pw.Row(
          mainAxisAlignment: pw.MainAxisAlignment.spaceBetween,
          children: [
            pw.Text('Designed by Mohammed Ahmed',
                style: const pw.TextStyle(
                    fontSize: 9, color: PdfColors.grey600)),
            pw.Text('Page ${ctx.pageNumber} / ${ctx.pagesCount}',
                style: const pw.TextStyle(
                    fontSize: 9, color: PdfColors.grey600)),
          ],
        ),
      ),
      build: (ctx) => [
        pw.Row(
          children: [
            if (logo != null)
              pw.Container(
                  width: 52,
                  height: 52,
                  margin: const pw.EdgeInsets.only(right: 12),
                  child: pw.Image(logo)),
            pw.Column(
              crossAxisAlignment: pw.CrossAxisAlignment.start,
              children: [
                pw.Text('COOL DAY',
                    style: pw.TextStyle(
                        fontSize: 20,
                        fontWeight: pw.FontWeight.bold,
                        color: PdfColor.fromHex('#D32F2F'))),
                pw.Text('Item Stock History / የዕቃ እንቅስቃሴ ታሪክ',
                    style: const pw.TextStyle(fontSize: 11)),
                pw.Text('Generated: ${dtf.format(DateTime.now())}',
                    style: const pw.TextStyle(
                        fontSize: 9, color: PdfColors.grey700)),
              ],
            ),
          ],
        ),
        pw.SizedBox(height: 12),
        pw.Container(
          padding: const pw.EdgeInsets.all(10),
          decoration: pw.BoxDecoration(
            color: PdfColors.grey100,
            borderRadius: pw.BorderRadius.circular(6),
            border: pw.Border.all(color: PdfColors.grey300),
          ),
          child: pw.Column(
            crossAxisAlignment: pw.CrossAxisAlignment.start,
            children: [
              pw.Text(item.name,
                  style: pw.TextStyle(
                      fontSize: 14, fontWeight: pw.FontWeight.bold)),
              pw.SizedBox(height: 4),
              pw.Text(
                  'P.N: ${item.partNo.isEmpty ? "-" : item.partNo}  |  Brand: ${item.brand.isEmpty ? "-" : item.brand}  |  Warehouse: ${item.warehouse}',
                  style: const pw.TextStyle(fontSize: 9.5)),
              pw.SizedBox(height: 4),
              pw.Text(
                  'Opening: ${item.opening}   |   In: ${item.stockIn}   |   Out: ${item.stockOut}   |   Remaining: ${item.remaining}',
                  style: pw.TextStyle(
                      fontSize: 10, fontWeight: pw.FontWeight.bold)),
            ],
          ),
        ),
        pw.SizedBox(height: 14),
        pw.TableHelper.fromTextArray(
          headerDecoration:
              pw.BoxDecoration(color: PdfColor.fromHex('#D32F2F')),
          headerStyle: pw.TextStyle(
              color: PdfColors.white,
              fontSize: 9,
              fontWeight: pw.FontWeight.bold),
          cellStyle: const pw.TextStyle(fontSize: 8.5),
          headers: [
            'Date',
            'Customer',
            'Phone',
            'Qty',
            'Unit Price',
            'Total ETB',
            'Payment',
            'Status'
          ],
          data: history.isEmpty
              ? [
                  ['-', 'No orders yet', '-', '-', '-', '-', '-', '-']
                ]
              : [
                  for (final o in history)
                    [
                      dtf.format(o.createdAt),
                      o.customer,
                      o.phone,
                      '${o.qty}',
                      fmtMoney(o.unitPrice),
                      fmtMoney(o.total),
                      o.payment,
                      o.status,
                    ],
                ],
        ),
      ],
    ),
  );

  final safeName = item.name.replaceAll(RegExp(r'[^a-zA-Z0-9_-]'), '_');
  await Printing.sharePdf(
      bytes: await doc.save(), filename: 'CoolDay_${safeName}_History.pdf');
}

Future<void> exportSingleItemExcel(StockItem item, List<OrderRec> history) async {
  final excel = xl.Excel.createExcel();
  final sheet = excel['Item History'];
  excel.delete('Sheet1');
  final dtf = DateFormat('yyyy-MM-dd HH:mm');

  sheet.appendRow([xl.TextCellValue('COOL DAY - Item Stock History')]);
  sheet.appendRow([xl.TextCellValue('Item'), xl.TextCellValue(item.name)]);
  sheet.appendRow([xl.TextCellValue('P.N'), xl.TextCellValue(item.partNo)]);
  sheet.appendRow(
      [xl.TextCellValue('Warehouse'), xl.TextCellValue(item.warehouse)]);
  sheet.appendRow([
    xl.TextCellValue('Opening'),
    xl.IntCellValue(item.opening),
    xl.TextCellValue('In'),
    xl.IntCellValue(item.stockIn),
    xl.TextCellValue('Out'),
    xl.IntCellValue(item.stockOut),
    xl.TextCellValue('Remaining'),
    xl.IntCellValue(item.remaining),
  ]);
  sheet.appendRow([]);
  sheet.appendRow([
    xl.TextCellValue('Date'),
    xl.TextCellValue('Customer'),
    xl.TextCellValue('Phone'),
    xl.TextCellValue('Qty'),
    xl.TextCellValue('Unit Price'),
    xl.TextCellValue('Total ETB'),
    xl.TextCellValue('Payment'),
    xl.TextCellValue('Status'),
    xl.TextCellValue('Warehouse'),
  ]);

  for (final o in history) {
    sheet.appendRow([
      xl.TextCellValue(dtf.format(o.createdAt)),
      xl.TextCellValue(o.customer),
      xl.TextCellValue(o.phone),
      xl.IntCellValue(o.qty),
      xl.DoubleCellValue(o.unitPrice),
      xl.DoubleCellValue(o.total),
      xl.TextCellValue(o.payment),
      xl.TextCellValue(o.status),
      xl.TextCellValue(o.warehouse),
    ]);
  }

  final bytes = excel.encode();
  if (bytes == null) return;
  final dir = await getTemporaryDirectory();
  final safeName = item.name.replaceAll(RegExp(r'[^a-zA-Z0-9_-]'), '_');
  final file = File('${dir.path}/CoolDay_${safeName}_History.xlsx');
  await file.writeAsBytes(bytes, flush: true);
  await Share.shareXFiles([XFile(file.path)],
      text: 'Cool Day Item History: ${item.name}');
}

// ============================================================================
// THEME & ROOT
// ============================================================================

ThemeData buildTheme(bool dark) {
  final scheme = dark
      ? const ColorScheme(
          brightness: Brightness.dark,
          primary: kRed,
          onPrimary: Colors.white,
          secondary: kRed,
          onSecondary: Colors.white,
          error: Color(0xFFEF5350),
          onError: Colors.white,
          surface: Color(0xFF141414),
          onSurface: Colors.white,
        )
      : const ColorScheme(
          brightness: Brightness.light,
          primary: kRed,
          onPrimary: Colors.white,
          secondary: kRed,
          onSecondary: Colors.white,
          error: Color(0xFFB00020),
          onError: Colors.white,
          surface: Colors.white,
          onSurface: Color(0xFF1A1A1A),
        );
  return ThemeData(
    useMaterial3: true,
    colorScheme: scheme,
    scaffoldBackgroundColor:
        dark ? const Color(0xFF0D0D0D) : const Color(0xFFF6F6F8),
    appBarTheme: AppBarTheme(
      backgroundColor: dark ? const Color(0xFF141414) : Colors.white,
      foregroundColor: dark ? Colors.white : const Color(0xFF1A1A1A),
      elevation: 0.5,
      scrolledUnderElevation: 0,
    ),
    cardTheme: CardThemeData(
      color: dark ? const Color(0xFF181818) : Colors.white,
      elevation: dark ? 0 : 1,
      margin: const EdgeInsets.symmetric(horizontal: 12, vertical: 5),
      shape: RoundedRectangleBorder(
        borderRadius: BorderRadius.circular(14),
        side: dark
            ? const BorderSide(color: Colors.white10)
            : const BorderSide(color: Color(0xFFEEEEEE)),
      ),
    ),
    inputDecorationTheme: InputDecorationTheme(
      filled: true,
      fillColor: dark ? const Color(0xFF1C1C1C) : Colors.white,
      border: OutlineInputBorder(
          borderRadius: BorderRadius.circular(12),
          borderSide: BorderSide(
              color: dark ? Colors.white12 : const Color(0xFFE0E0E0))),
      enabledBorder: OutlineInputBorder(
          borderRadius: BorderRadius.circular(12),
          borderSide: BorderSide(
              color: dark ? Colors.white12 : const Color(0xFFE0E0E0))),
      isDense: true,
    ),
    navigationBarTheme: NavigationBarThemeData(
      backgroundColor: dark ? const Color(0xFF141414) : Colors.white,
      indicatorColor: kRed.withValues(alpha: 0.16),
    ),
    snackBarTheme: const SnackBarThemeData(behavior: SnackBarBehavior.floating),
  );
}

void main() {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(const CoolDayApp());
}

class CoolDayApp extends StatefulWidget {
  const CoolDayApp({super.key});

  @override
  State<CoolDayApp> createState() => _CoolDayAppState();
}

class _CoolDayAppState extends State<CoolDayApp> {
  final AppState _state = AppState();

  @override
  void dispose() {
    _state.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    return AppScope(
      state: _state,
      child: Builder(builder: (ctx) {
        final app = AppScope.of(ctx);
        return MaterialApp(
          title: 'Cool Day Store Order',
          debugShowCheckedModeBanner: false,
          themeMode: app.dark ? ThemeMode.dark : ThemeMode.light,
          theme: buildTheme(false),
          darkTheme: buildTheme(true),
          home: const RootGate(),
        );
      }),
    );
  }
}

class RootGate extends StatefulWidget {
  const RootGate({super.key});

  @override
  State<RootGate> createState() => _RootGateState();
}

class _RootGateState extends State<RootGate> {
  bool _splashDone = false;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final Widget child;
    if (!_splashDone) {
      child = SplashScreen(
        key: const ValueKey('splash'),
        onDone: () {
          if (mounted) setState(() => _splashDone = true);
        },
      );
    } else if (app.role == null) {
      child = const LoginScreen(key: ValueKey('login'));
    } else {
      child = const HomeScreen(key: ValueKey('home'));
    }
    return AnimatedSwitcher(
      duration: const Duration(milliseconds: 400),
      child: child,
    );
  }
}

// ============================================================================
// MINIMALIST LOGO, LANGUAGE PILL & SPLASH SCREEN
// ============================================================================

class CoolDayLogoWidget extends StatelessWidget {
  const CoolDayLogoWidget({super.key, this.size = 110});

  final double size;

  @override
  Widget build(BuildContext context) {
    return Column(
      mainAxisSize: MainAxisSize.min,
      children: [
        ClipRRect(
          borderRadius: BorderRadius.circular(size * 0.2),
          child: Image.asset(
            'assets/icon.png',
            width: size,
            height: size,
            fit: BoxFit.contain,
            errorBuilder: (_, __, ___) => Container(
              width: size,
              height: size,
              decoration: BoxDecoration(
                color: kRed.withValues(alpha: 0.1),
                borderRadius: BorderRadius.circular(size * 0.2),
              ),
              child: Icon(Icons.ac_unit, color: kRed, size: size * 0.55),
            ),
          ),
        ),
        SizedBox(height: size * 0.1),
        Text(
          'COOL DAY',
          style: TextStyle(
            color: kRed,
            fontWeight: FontWeight.w900,
            fontSize: size * 0.24,
            letterSpacing: 3,
          ),
        ),
      ],
    );
  }
}

class LangPill extends StatelessWidget {
  const LangPill({super.key});

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return InkWell(
      onTap: app.toggleLang,
      borderRadius: BorderRadius.circular(20),
      child: Container(
        padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 5),
        decoration: BoxDecoration(
          borderRadius: BorderRadius.circular(20),
          border: Border.all(color: kRed.withValues(alpha: 0.5)),
          color: kRed.withValues(alpha: 0.08),
        ),
        child: Text(
          app.lang == 'am' ? 'EN' : 'አማ',
          style: const TextStyle(
            color: kRed,
            fontSize: 12,
            fontWeight: FontWeight.w800,
          ),
        ),
      ),
    );
  }
}

class SplashScreen extends StatefulWidget {
  const SplashScreen({super.key, required this.onDone});

  final VoidCallback onDone;

  @override
  State<SplashScreen> createState() => _SplashScreenState();
}

class _SplashScreenState extends State<SplashScreen>
    with SingleTickerProviderStateMixin {
  late final AnimationController _ctrl;
  late final Animation<double> _fade;
  late final Animation<double> _scale;

  @override
  void initState() {
    super.initState();
    _ctrl = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 1600));
    _fade = CurvedAnimation(
        parent: _ctrl,
        curve: const Interval(0.0, 0.55, curve: Curves.easeOut));
    _scale = Tween<double>(begin: 0.92, end: 1.0).animate(CurvedAnimation(
        parent: _ctrl,
        curve: const Interval(0.0, 0.65, curve: Curves.easeOutCubic)));
    _ctrl.forward().whenComplete(() {
      if (mounted) widget.onDone();
    });
  }

  @override
  void dispose() {
    _ctrl.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final isDark = Theme.of(context).brightness == Brightness.dark;
    return Scaffold(
      backgroundColor: isDark ? const Color(0xFF0D0D0D) : Colors.white,
      body: SafeArea(
        child: Column(
          children: [
            const Spacer(),
            Center(
              child: FadeTransition(
                opacity: _fade,
                child: ScaleTransition(
                  scale: _scale,
                  child: Column(
                    mainAxisSize: MainAxisSize.min,
                    children: [
                      const CoolDayLogoWidget(size: 112),
                      const SizedBox(height: 24),
                      SizedBox(
                        width: 140,
                        child: AnimatedBuilder(
                          animation: _ctrl,
                          builder: (_, __) => ClipRRect(
                            borderRadius: BorderRadius.circular(2),
                            child: LinearProgressIndicator(
                              value: _ctrl.value,
                              minHeight: 3,
                              backgroundColor: kRed.withValues(alpha: 0.14),
                              valueColor:
                                  const AlwaysStoppedAnimation<Color>(kRed),
                            ),
                          ),
                        ),
                      ),
                    ],
                  ),
                ),
              ),
            ),
            const Spacer(),
            Padding(
              padding: const EdgeInsets.only(bottom: 20),
              child: Text(
                'Designed by Mohammed Ahmed',
                style: TextStyle(
                  color: muted(context),
                  fontSize: 11.5,
                  fontWeight: FontWeight.w500,
                  letterSpacing: 0.4,
                ),
              ),
            ),
          ],
        ),
      ),
    );
  }
}

// ============================================================================
// TELEGRAM-STYLE INSTANT 4-DIGIT PIN LOGIN
// ============================================================================

class LoginScreen extends StatefulWidget {
  const LoginScreen({super.key});

  @override
  State<LoginScreen> createState() => _LoginScreenState();
}

class _LoginScreenState extends State<LoginScreen>
    with SingleTickerProviderStateMixin {
  String _pin = '';
  bool _wrong = false;
  late final AnimationController _shake;

  @override
  void initState() {
    super.initState();
    _shake = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 350));
  }

  @override
  void dispose() {
    _shake.dispose();
    super.dispose();
  }

  void _onDigit(String d) {
    if (_pin.length >= 4) return;
    HapticFeedback.lightImpact();
    setState(() {
      _wrong = false;
      _pin += d;
    });
    if (_pin.length == 4) {
      final app = AppScope.of(context);
      final ok = app.loginInstant(_pin);
      if (!ok) {
        HapticFeedback.heavyImpact();
        setState(() => _wrong = true);
        _shake.forward(from: 0).whenComplete(() {
          if (mounted) {
            setState(() => _pin = '');
          }
        });
      }
    }
  }

  void _onBackspace() {
    if (_pin.isEmpty) return;
    HapticFeedback.selectionClick();
    setState(() {
      _wrong = false;
      _pin = _pin.substring(0, _pin.length - 1);
    });
  }

  Widget _keyBtn(String label, {VoidCallback? onTap, IconData? icon}) {
    final isDark = Theme.of(context).brightness == Brightness.dark;
    return Material(
      color: isDark ? const Color(0xFF1A1A1A) : Colors.white,
      shape: const CircleBorder(),
      elevation: isDark ? 0 : 1,
      shadowColor: Colors.black12,
      child: InkWell(
        customBorder: const CircleBorder(),
        onTap: onTap,
        child: SizedBox(
          width: 72,
          height: 72,
          child: Center(
            child: icon != null
                ? Icon(icon, size: 24, color: kRed)
                : Text(
                    label,
                    style: const TextStyle(
                        fontSize: 26, fontWeight: FontWeight.w500),
                  ),
          ),
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return Scaffold(
      body: SafeArea(
        child: Column(
          children: [
            Padding(
              padding: const EdgeInsets.symmetric(horizontal: 14, vertical: 8),
              child: Row(
                mainAxisAlignment: MainAxisAlignment.end,
                children: [
                  const LangPill(),
                  const SizedBox(width: 6),
                  IconButton(
                    tooltip: app.t('theme'),
                    icon: Icon(app.dark ? Icons.light_mode : Icons.dark_mode,
                        size: 21),
                    onPressed: app.toggleTheme,
                  ),
                ],
              ),
            ),
            const Spacer(),
            const CoolDayLogoWidget(size: 74),
            const SizedBox(height: 18),
            Text(
              _wrong ? app.t('wrong_pin') : app.t('enter_pin'),
              style: TextStyle(
                fontSize: 15,
                fontWeight: FontWeight.w600,
                color: _wrong ? kRed : muted(context),
              ),
            ),
            const SizedBox(height: 20),
            AnimatedBuilder(
              animation: _shake,
              builder: (_, child) {
                final dx =
                    _wrong ? 10 * (1 - _shake.value) * ((_shake.value * 12).toInt().isEven ? 1 : -1) : 0.0;
                return Transform.translate(offset: Offset(dx, 0), child: child);
              },
              child: Row(
                mainAxisAlignment: MainAxisAlignment.center,
                children: List.generate(4, (i) {
                  final filled = i < _pin.length;
                  return AnimatedContainer(
                    duration: const Duration(milliseconds: 140),
                    margin: const EdgeInsets.symmetric(horizontal: 11),
                    width: filled ? 18 : 15,
                    height: filled ? 18 : 15,
                    decoration: BoxDecoration(
                      shape: BoxShape.circle,
                      color: filled ? kRed : Colors.transparent,
                      border: Border.all(
                        color: filled ? kRed : muted(context),
                        width: 2,
                      ),
                    ),
                  );
                }),
              ),
            ),
            const SizedBox(height: 30),
            ConstrainedBox(
              constraints: const BoxConstraints(maxWidth: 280),
              child: Column(
                children: [
                  for (final row in [
                    ['1', '2', '3'],
                    ['4', '5', '6'],
                    ['7', '8', '9'],
                  ])
                    Padding(
                      padding: const EdgeInsets.symmetric(vertical: 7),
                      child: Row(
                        mainAxisAlignment: MainAxisAlignment.spaceBetween,
                        children: [
                          for (final d in row)
                            _keyBtn(d, onTap: () => _onDigit(d)),
                        ],
                      ),
                    ),
                  Padding(
                    padding: const EdgeInsets.symmetric(vertical: 7),
                    child: Row(
                      mainAxisAlignment: MainAxisAlignment.spaceBetween,
                      children: [
                        const SizedBox(width: 72, height: 72),
                        _keyBtn('0', onTap: () => _onDigit('0')),
                        _keyBtn('',
                            icon: Icons.backspace_outlined,
                            onTap: _onBackspace),
                      ],
                    ),
                  ),
                ],
              ),
            ),
            const Spacer(),
            Padding(
              padding: const EdgeInsets.only(bottom: 18),
              child: Text(
                'Designed by Mohammed Ahmed',
                style: TextStyle(
                  color: muted(context),
                  fontSize: 11.5,
                  fontWeight: FontWeight.w500,
                ),
              ),
            ),
          ],
        ),
      ),
    );
  }
}

// ============================================================================
// HOME SHELL (Role Based Tabs)
// ============================================================================

class _TabDef {
  const _TabDef(this.icon, this.key, this.page);
  final IconData icon;
  final String key;
  final Widget page;
}

class HomeScreen extends StatefulWidget {
  const HomeScreen({super.key});

  @override
  State<HomeScreen> createState() => _HomeScreenState();
}

class _HomeScreenState extends State<HomeScreen> {
  String _view = '';
  int _tab = 0;

  List<_TabDef> _tabsFor(String view) {
    switch (view) {
      case 'sales':
        return [
          const _TabDef(Icons.inventory_2_outlined, 'tab_stock',
              StockTab(canEdit: false, canDelete: false)),
          const _TabDef(
              Icons.add_shopping_cart, 'tab_new_order', NewOrderTab()),
          const _TabDef(Icons.receipt_long_outlined, 'tab_orders',
              OrdersTab(manage: false, canReport: false)),
        ];
      case 'store':
        return [
          const _TabDef(
              Icons.local_shipping_outlined, 'tab_dispatch', DispatchTab()),
          const _TabDef(Icons.receipt_long_outlined, 'tab_orders',
              OrdersTab(manage: false, canReport: false)),
          const _TabDef(Icons.inventory_2_outlined, 'tab_stock',
              StockTab(canEdit: true, canDelete: false)),
        ];
      default:
        return [
          const _TabDef(
              Icons.dashboard_outlined, 'tab_dashboard', DashboardTab()),
          const _TabDef(Icons.inventory_2_outlined, 'tab_stock',
              StockTab(canEdit: true, canDelete: true)),
          const _TabDef(Icons.receipt_long_outlined, 'tab_orders',
              OrdersTab(manage: true, canReport: true)),
          const _TabDef(Icons.settings_outlined, 'tab_settings', SettingsTab()),
        ];
    }
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final role = app.role ?? 'sales';
    final view = role == 'admin' ? (_view.isEmpty ? 'admin' : _view) : role;
    final tabs = _tabsFor(view);
    final idx = _tab >= tabs.length ? 0 : _tab;

    return Scaffold(
      appBar: AppBar(
        titleSpacing: 12,
        title: Row(
          children: [
            ClipRRect(
              borderRadius: BorderRadius.circular(8),
              child: Image.asset('assets/icon.png',
                  width: 30,
                  height: 30,
                  errorBuilder: (_, __, ___) =>
                      const Icon(Icons.ac_unit, color: kRed)),
            ),
            const SizedBox(width: 8),
            Expanded(
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  const Text('COOL DAY',
                      style: TextStyle(
                          fontSize: 15,
                          fontWeight: FontWeight.w900,
                          color: kRed,
                          letterSpacing: 1.2)),
                  Text(app.t('role_$role'),
                      style: TextStyle(fontSize: 11, color: muted(context))),
                ],
              ),
            ),
          ],
        ),
        actions: [
          Icon(Icons.circle,
              size: 10,
              color: app.online ? const Color(0xFF2E7D32) : Colors.amber),
          IconButton(
            tooltip: app.t('refresh'),
            onPressed: app.loading ? null : () => app.refresh(),
            icon: app.loading
                ? const SizedBox(
                    width: 16,
                    height: 16,
                    child: CircularProgressIndicator(strokeWidth: 2))
                : const Icon(Icons.refresh, size: 21),
          ),
          const Center(child: LangPill()),
          PopupMenuButton<String>(
            onSelected: (v) {
              if (v == 'theme') app.toggleTheme();
              if (v == 'logout') app.logout();
            },
            itemBuilder: (_) => [
              PopupMenuItem(
                value: 'theme',
                child: Row(children: [
                  Icon(app.dark ? Icons.light_mode : Icons.dark_mode, size: 20),
                  const SizedBox(width: 10),
                  Text(app.t('theme')),
                ]),
              ),
              PopupMenuItem(
                value: 'logout',
                child: Row(children: [
                  const Icon(Icons.logout, size: 20, color: kRed),
                  const SizedBox(width: 10),
                  Text(app.t('logout'), style: const TextStyle(color: kRed)),
                ]),
              ),
            ],
          ),
        ],
      ),
      body: Column(
        children: [
          if (!app.online)
            Container(
              width: double.infinity,
              color: const Color(0xFFEF6C00),
              padding: const EdgeInsets.symmetric(vertical: 4, horizontal: 12),
              child: Text(app.t('offline'),
                  textAlign: TextAlign.center,
                  style: const TextStyle(
                      color: Colors.white,
                      fontSize: 12,
                      fontWeight: FontWeight.w600)),
            ),
          if (role == 'admin')
            Padding(
              padding: const EdgeInsets.fromLTRB(12, 8, 12, 2),
              child: SizedBox(
                width: double.infinity,
                child: SegmentedButton<String>(
                  showSelectedIcon: false,
                  segments: [
                    ButtonSegment<String>(
                        value: 'admin', label: Text(app.t('role_admin'))),
                    ButtonSegment<String>(
                        value: 'sales', label: Text(app.t('role_sales'))),
                    ButtonSegment<String>(
                        value: 'store', label: Text(app.t('role_store'))),
                  ],
                  selected: {view},
                  onSelectionChanged: (s) => setState(() {
                    _view = s.first;
                    _tab = 0;
                  }),
                ),
              ),
            ),
          Expanded(
            child: IndexedStack(
              key: ValueKey(view),
              index: idx,
              children: [for (final t in tabs) t.page],
            ),
          ),
        ],
      ),
      bottomNavigationBar: NavigationBar(
        selectedIndex: idx,
        onDestinationSelected: (i) => setState(() => _tab = i),
        destinations: [
          for (final t in tabs)
            NavigationDestination(icon: Icon(t.icon), label: app.t(t.key)),
        ],
      ),
    );
  }
}

// ============================================================================
// SHARED WIDGETS
// ============================================================================

class StatusBadge extends StatelessWidget {
  const StatusBadge(this.label, this.color, {super.key});
  final String label;
  final Color color;

  @override
  Widget build(BuildContext context) {
    return Container(
      padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 3),
      decoration: BoxDecoration(
        color: color.withValues(alpha: 0.14),
        borderRadius: BorderRadius.circular(20),
      ),
      child: Text(label,
          style: TextStyle(
              color: color, fontSize: 11, fontWeight: FontWeight.w700)),
    );
  }
}

class ItemThumb extends StatelessWidget {
  const ItemThumb({super.key, required this.photoB64, this.size = 68});
  final String photoB64;
  final double size;

  @override
  Widget build(BuildContext context) {
    Widget child;
    if (photoB64.isNotEmpty) {
      try {
        final bytes = base64Decode(photoB64);
        child = GestureDetector(
          onTap: () => showDialog(
            context: context,
            builder: (ctx) => Dialog(
              backgroundColor: Colors.black,
              child: InteractiveViewer(
                child: Image.memory(bytes, fit: BoxFit.contain),
              ),
            ),
          ),
          child: Image.memory(bytes,
              width: size, height: size, fit: BoxFit.cover),
        );
      } catch (_) {
        child = _placeholder();
      }
    } else {
      child = _placeholder();
    }
    return ClipRRect(
      borderRadius: BorderRadius.circular(10),
      child: SizedBox(width: size, height: size, child: child),
    );
  }

  Widget _placeholder() => Container(
        color: kRed.withValues(alpha: 0.08),
        child: Icon(Icons.inventory_2_outlined,
            color: kRed.withValues(alpha: 0.6), size: size * 0.42),
      );
}

Future<bool> confirmDialog(BuildContext context, String message) async {
  final app = AppScope.of(context);
  final r = await showDialog<bool>(
    context: context,
    builder: (d) => AlertDialog(
      content: Text(message),
      actions: [
        TextButton(
            onPressed: () => Navigator.pop(d, false),
            child: Text(app.t('cancel'))),
        FilledButton(
            onPressed: () => Navigator.pop(d, true),
            child: Text(app.t('delete'))),
      ],
    ),
  );
  return r == true;
}

class QtyDialog extends StatefulWidget {
  const QtyDialog({super.key, required this.title});
  final String title;

  @override
  State<QtyDialog> createState() => _QtyDialogState();
}

class _QtyDialogState extends State<QtyDialog> {
  final TextEditingController _c = TextEditingController();
  String? _err;

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return AlertDialog(
      title: Text(widget.title),
      content: TextField(
        controller: _c,
        autofocus: true,
        keyboardType: TextInputType.number,
        inputFormatters: [FilteringTextInputFormatter.digitsOnly],
        decoration: InputDecoration(labelText: app.t('qty'), errorText: _err),
      ),
      actions: [
        TextButton(
            onPressed: () => Navigator.pop(context),
            child: Text(app.t('cancel'))),
        FilledButton(
          onPressed: () {
            final q = int.tryParse(_c.text.trim());
            if (q == null || q <= 0) {
              setState(() => _err = app.t('invalid_number'));
              return;
            }
            Navigator.pop(context, q);
          },
          child: Text(app.t('save')),
        ),
      ],
    );
  }
}

// ============================================================================
// FULL-SCREEN ADD PRODUCT (Clean Layout + Photo Picker + Optional Prices)
// ============================================================================

class AddProductScreen extends StatefulWidget {
  const AddProductScreen({super.key});

  @override
  State<AddProductScreen> createState() => _AddProductScreenState();
}

class _AddProductScreenState extends State<AddProductScreen> {
  final _form = GlobalKey<FormState>();
  final _name = TextEditingController();
  final _part = TextEditingController();
  final _barcode = TextEditingController();
  final _buy = TextEditingController();
  final _sell = TextEditingController();
  final _qty = TextEditingController(text: '0');
  final _brand = TextEditingController();
  final _loc = TextEditingController();
  final _supplier = TextEditingController();

  String _wh = kWarehouses.first;
  String _photoB64 = '';
  bool _showOpt = false;
  bool _saving = false;

  @override
  void dispose() {
    _name.dispose();
    _part.dispose();
    _barcode.dispose();
    _buy.dispose();
    _sell.dispose();
    _qty.dispose();
    _brand.dispose();
    _loc.dispose();
    _supplier.dispose();
    super.dispose();
  }

  Future<void> _pickPhoto(ImageSource src) async {
    try {
      final picker = ImagePicker();
      final x = await picker.pickImage(
          source: src, maxWidth: 400, maxHeight: 400, imageQuality: 60);
      if (x == null) return;
      final bytes = await x.readAsBytes();
      if (!mounted) return;
      setState(() => _photoB64 = base64Encode(bytes));
    } catch (_) {
      if (mounted) toast(context, 'Could not pick image');
    }
  }

  void _showPhotoSheet() {
    final app = AppScope.of(context);
    showModalBottomSheet(
      context: context,
      builder: (ctx) => SafeArea(
        child: Wrap(
          children: [
            ListTile(
              leading: const Icon(Icons.camera_alt, color: kRed),
              title: Text(app.t('camera')),
              onTap: () {
                Navigator.pop(ctx);
                _pickPhoto(ImageSource.camera);
              },
            ),
            ListTile(
              leading: const Icon(Icons.photo_library, color: kRed),
              title: Text(app.t('gallery')),
              onTap: () {
                Navigator.pop(ctx);
                _pickPhoto(ImageSource.gallery);
              },
            ),
            if (_photoB64.isNotEmpty)
              ListTile(
                leading: const Icon(Icons.delete_outline, color: Colors.grey),
                title: Text(app.t('remove_photo')),
                onTap: () {
                  Navigator.pop(ctx);
                  setState(() => _photoB64 = '');
                },
              ),
          ],
        ),
      ),
    );
  }

  Future<void> _save() async {
    final app = AppScope.of(context);
    if (!_form.currentState!.validate()) return;
    setState(() => _saving = true);
    final item = StockItem(
      id: '',
      name: _name.text.trim(),
      partNo: _part.text.trim(),
      barcode: _barcode.text.trim(),
      brand: _brand.text.trim(),
      supplier: _supplier.text.trim(),
      warehouse: _wh,
      opening: int.tryParse(_qty.text.trim()) ?? 0,
      purchase: _num(_buy.text),
      selling: _num(_sell.text),
      location: _loc.text.trim(),
      photoB64: _photoB64,
    );
    final err = await app.addProduct(item);
    if (!mounted) return;
    setState(() => _saving = false);
    if (err != null) {
      toast(context, app.t(err));
    } else {
      toast(context, app.t('saved'));
      Navigator.pop(context);
    }
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return Scaffold(
      appBar: AppBar(title: Text(app.t('add_product'))),
      body: Form(
        key: _form,
        child: ListView(
          padding: const EdgeInsets.all(14),
          children: [
            // Top Item Image Banner
            InkWell(
              onTap: _showPhotoSheet,
              borderRadius: BorderRadius.circular(14),
              child: Container(
                height: 145,
                decoration: BoxDecoration(
                  color: Theme.of(context).colorScheme.surface,
                  borderRadius: BorderRadius.circular(14),
                  border: Border.all(
                      color: kRed.withValues(alpha: 0.25), width: 1.2),
                ),
                child: _photoB64.isNotEmpty
                    ? ClipRRect(
                        borderRadius: BorderRadius.circular(13),
                        child: Image.memory(base64Decode(_photoB64),
                            fit: BoxFit.cover, width: double.infinity),
                      )
                    : Column(
                        mainAxisAlignment: MainAxisAlignment.center,
                        children: [
                          CircleAvatar(
                            radius: 28,
                            backgroundColor: kRed.withValues(alpha: 0.1),
                            child: const Icon(Icons.camera_alt_outlined,
                                color: kRed, size: 28),
                          ),
                          const SizedBox(height: 8),
                          Text(app.t('item_image'),
                              style: TextStyle(
                                  fontWeight: FontWeight.w600,
                                  color: muted(context))),
                        ],
                      ),
              ),
            ),
            const SizedBox(height: 14),
            TextFormField(
              controller: _name,
              decoration: InputDecoration(labelText: app.t('item_name')),
              validator: (v) =>
                  (v == null || v.trim().isEmpty) ? app.t('required') : null,
            ),
            const SizedBox(height: 10),
            Row(
              children: [
                Expanded(
                  child: TextFormField(
                    controller: _part,
                    decoration: InputDecoration(labelText: app.t('part_no')),
                  ),
                ),
                const SizedBox(width: 10),
                Expanded(
                  child: TextFormField(
                    controller: _barcode,
                    decoration: InputDecoration(labelText: app.t('barcode')),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 10),
            TextFormField(
              controller: _buy,
              keyboardType:
                  const TextInputType.numberWithOptions(decimal: true),
              decoration: InputDecoration(labelText: app.t('purchase_price')),
            ),
            const SizedBox(height: 10),
            TextFormField(
              controller: _sell,
              keyboardType:
                  const TextInputType.numberWithOptions(decimal: true),
              decoration: InputDecoration(labelText: app.t('selling_price')),
            ),
            const SizedBox(height: 10),
            Row(
              children: [
                Expanded(
                  flex: 2,
                  child: TextFormField(
                    controller: _qty,
                    keyboardType: TextInputType.number,
                    inputFormatters: [FilteringTextInputFormatter.digitsOnly],
                    decoration:
                        InputDecoration(labelText: app.t('opening_qty')),
                  ),
                ),
                const SizedBox(width: 10),
                Expanded(
                  flex: 3,
                  child: DropdownButtonFormField<String>(
                    value: _wh,
                    isExpanded: true,
                    decoration: InputDecoration(labelText: app.t('warehouse')),
                    items: [
                      for (final w in kWarehouses)
                        DropdownMenuItem(
                            value: w,
                            child: Text(w, overflow: TextOverflow.ellipsis)),
                    ],
                    onChanged: (v) => setState(() => _wh = v ?? _wh),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 10),
            TextButton.icon(
              onPressed: () => setState(() => _showOpt = !_showOpt),
              icon: Icon(
                  _showOpt ? Icons.keyboard_arrow_up : Icons.keyboard_arrow_down,
                  color: kRed),
              label: Text(
                _showOpt ? app.t('hide_opt') : app.t('show_all_opt'),
                style: const TextStyle(color: kRed, fontWeight: FontWeight.w600),
              ),
            ),
            if (_showOpt) ...[
              TextFormField(
                controller: _brand,
                decoration: InputDecoration(labelText: app.t('brand')),
              ),
              const SizedBox(height: 10),
              TextFormField(
                controller: _loc,
                decoration: InputDecoration(labelText: app.t('location')),
              ),
              const SizedBox(height: 10),
              TextFormField(
                controller: _supplier,
                decoration: InputDecoration(labelText: app.t('supplier')),
              ),
              const SizedBox(height: 10),
            ],
            const SizedBox(height: 80),
          ],
        ),
      ),
      bottomNavigationBar: SafeArea(
        child: Padding(
          padding: const EdgeInsets.fromLTRB(14, 6, 14, 12),
          child: SizedBox(
            height: 50,
            child: FilledButton(
              onPressed: _saving ? null : _save,
              style: FilledButton.styleFrom(
                shape: RoundedRectangleBorder(
                    borderRadius: BorderRadius.circular(12)),
              ),
              child: _saving
                  ? const SizedBox(
                      width: 20,
                      height: 20,
                      child: CircularProgressIndicator(
                          strokeWidth: 2, color: Colors.white))
                  : Text(app.t('add_and_back'),
                      style: const TextStyle(
                          fontSize: 16, fontWeight: FontWeight.bold)),
            ),
          ),
        ),
      ),
    );
  }
}

// ============================================================================
// ITEM HISTORY SHEET (Per-Item Orders + Single-Item PDF & Excel)
// ============================================================================

Future<void> showItemHistory(BuildContext context, StockItem item) async {
  await showModalBottomSheet<void>(
    context: context,
    isScrollControlled: true,
    useSafeArea: true,
    backgroundColor: Colors.transparent,
    builder: (_) => ItemHistorySheet(item: item),
  );
}

class ItemHistorySheet extends StatefulWidget {
  const ItemHistorySheet({super.key, required this.item});
  final StockItem item;

  @override
  State<ItemHistorySheet> createState() => _ItemHistorySheetState();
}

class _ItemHistorySheetState extends State<ItemHistorySheet> {
  bool _busyPdf = false;
  bool _busyXl = false;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final item = widget.item;
    final history = app.orders.where((o) => o.itemId == item.id).toList();
    final dtf = DateFormat('yyyy-MM-dd HH:mm');

    return DraggableScrollableSheet(
      initialChildSize: 0.78,
      minChildSize: 0.45,
      maxChildSize: 0.96,
      expand: false,
      builder: (ctx, sc) => Container(
        decoration: BoxDecoration(
          color: Theme.of(ctx).colorScheme.surface,
          borderRadius: const BorderRadius.vertical(top: Radius.circular(20)),
        ),
        child: ListView(
          controller: sc,
          padding: const EdgeInsets.all(16),
          children: [
            Center(
              child: Container(
                width: 40,
                height: 4,
                margin: const EdgeInsets.only(bottom: 14),
                decoration: BoxDecoration(
                    color: muted(ctx), borderRadius: BorderRadius.circular(2)),
              ),
            ),
            Row(
              children: [
                ItemThumb(photoB64: item.photoB64, size: 64),
                const SizedBox(width: 12),
                Expanded(
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: [
                      Text(item.name,
                          style: const TextStyle(
                              fontSize: 17, fontWeight: FontWeight.bold)),
                      Text(
                          'P.N: ${item.partNo.isEmpty ? "-" : item.partNo}  •  ${item.warehouse}',
                          style: TextStyle(color: muted(ctx), fontSize: 12)),
                      const SizedBox(height: 4),
                      StatusBadge(app.t(item.status), stockColor(item.status)),
                    ],
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Row(
              mainAxisAlignment: MainAxisAlignment.spaceAround,
              children: [
                _miniStat(app.t('opening_stock'), '${item.opening}'),
                _miniStat(app.t('stock_in_total'), '${item.stockIn}'),
                _miniStat(app.t('stock_out_total'), '${item.stockOut}'),
                _miniStat(app.t('remaining'), '${item.remaining}', bold: true),
              ],
            ),
            const SizedBox(height: 14),
            Row(
              children: [
                Expanded(
                  child: FilledButton.icon(
                    onPressed: _busyPdf
                        ? null
                        : () async {
                            setState(() => _busyPdf = true);
                            await exportSingleItemPdf(item, history);
                            if (mounted) setState(() => _busyPdf = false);
                          },
                    icon: const Icon(Icons.picture_as_pdf, size: 18),
                    label: Text(app.t('export_pdf'),
                        style: const TextStyle(fontSize: 12)),
                  ),
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: OutlinedButton.icon(
                    onPressed: _busyXl
                        ? null
                        : () async {
                            setState(() => _busyXl = true);
                            await exportSingleItemExcel(item, history);
                            if (mounted) setState(() => _busyXl = false);
                          },
                    icon: const Icon(Icons.table_chart,
                        size: 18, color: Color(0xFF2E7D32)),
                    label: Text(app.t('export_excel'),
                        style: const TextStyle(
                            fontSize: 12, color: Color(0xFF2E7D32))),
                  ),
                ),
              ],
            ),
            const Divider(height: 24),
            Text('${app.t('item_history')} (${history.length})',
                style:
                    const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
            const SizedBox(height: 8),
            if (history.isEmpty)
              Padding(
                padding: const EdgeInsets.all(24),
                child: Center(child: Text(app.t('no_history'))),
              ),
            for (final o in history)
              Card(
                margin: const EdgeInsets.symmetric(vertical: 4),
                child: ListTile(
                  title: Text('${o.customer} (${o.qty} PCS)',
                      style: const TextStyle(fontWeight: FontWeight.w600)),
                  subtitle: Text(
                      '${dtf.format(o.createdAt)} • ${o.phone}\n${fmtMoney(o.unitPrice)} × ${o.qty} = ${fmtMoney(o.total)} ETB • ${app.t(o.payment)}'),
                  trailing:
                      StatusBadge(app.t(o.status), orderColor(o.status)),
                ),
              ),
          ],
        ),
      ),
    );
  }

  Widget _miniStat(String l, String v, {bool bold = false}) => Column(
        children: [
          Text(l, style: TextStyle(fontSize: 11, color: muted(context))),
          Text(v,
              style: TextStyle(
                  fontSize: bold ? 18 : 15,
                  fontWeight: FontWeight.bold,
                  color: bold ? kRed : null)),
        ],
      );
}

// ============================================================================
// STOCK TAB (Yene Stock–Style Cards with Photo Thumbnails)
// ============================================================================

class StockTab extends StatefulWidget {
  const StockTab({super.key, required this.canEdit, required this.canDelete});
  final bool canEdit;
  final bool canDelete;

  @override
  State<StockTab> createState() => _StockTabState();
}

class _StockTabState extends State<StockTab> {
  final TextEditingController _search = TextEditingController();
  String _wh = 'all';

  @override
  void dispose() {
    _search.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final q = _search.text.trim().toLowerCase();
    final list = app.stock.where((s) {
      if (_wh != 'all' && s.warehouse != _wh) return false;
      if (q.isEmpty) return true;
      return s.name.toLowerCase().contains(q) ||
          s.partNo.toLowerCase().contains(q) ||
          s.brand.toLowerCase().contains(q);
    }).toList();

    return Scaffold(
      backgroundColor: Colors.transparent,
      floatingActionButton: widget.canEdit
          ? FloatingActionButton.extended(
              heroTag: null,
              onPressed: () => Navigator.of(context).push(
                  MaterialPageRoute(builder: (_) => const AddProductScreen())),
              icon: const Icon(Icons.add),
              label: Text(app.t('add_product')),
            )
          : null,
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(12, 10, 12, 4),
            child: TextField(
              controller: _search,
              onChanged: (_) => setState(() {}),
              decoration: InputDecoration(
                hintText: app.t('search'),
                prefixIcon: const Icon(Icons.search),
                suffixIcon: q.isEmpty
                    ? null
                    : IconButton(
                        icon: const Icon(Icons.clear),
                        onPressed: () => setState(() => _search.clear()),
                      ),
              ),
            ),
          ),
          SizedBox(
            height: 46,
            child: ListView(
              scrollDirection: Axis.horizontal,
              padding: const EdgeInsets.symmetric(horizontal: 10),
              children: [
                for (final w in ['all', ...kWarehouses])
                  Padding(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 3, vertical: 6),
                    child: ChoiceChip(
                      label: Text(w == 'all' ? app.t('all') : w,
                          style: const TextStyle(fontSize: 12)),
                      selected: _wh == w,
                      onSelected: (_) => setState(() => _wh = w),
                    ),
                  ),
              ],
            ),
          ),
          Expanded(
            child: RefreshIndicator(
              onRefresh: () => app.refresh(silent: true),
              child: list.isEmpty
                  ? ListView(
                      physics: const AlwaysScrollableScrollPhysics(),
                      children: [
                        const SizedBox(height: 80),
                        Center(child: Text(app.t('no_items'))),
                      ],
                    )
                  : ListView.builder(
                      physics: const AlwaysScrollableScrollPhysics(),
                      padding: const EdgeInsets.only(bottom: 90),
                      itemCount: list.length,
                      itemBuilder: (_, i) => _StockRowCard(
                        item: list[i],
                        canEdit: widget.canEdit,
                        canDelete: widget.canDelete,
                      ),
                    ),
            ),
          ),
        ],
      ),
    );
  }
}

class _StockRowCard extends StatelessWidget {
  const _StockRowCard({
    required this.item,
    required this.canEdit,
    required this.canDelete,
  });

  final StockItem item;
  final bool canEdit;
  final bool canDelete;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return Card(
      child: InkWell(
        borderRadius: BorderRadius.circular(14),
        onTap: () => showItemHistory(context, item),
        child: Padding(
          padding: const EdgeInsets.all(10),
          child: Row(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              ItemThumb(photoB64: item.photoB64, size: 68),
              const SizedBox(width: 12),
              Expanded(
                child: Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Text(item.name,
                        maxLines: 1,
                        overflow: TextOverflow.ellipsis,
                        style: const TextStyle(
                            fontWeight: FontWeight.w700, fontSize: 15)),
                    const SizedBox(height: 2),
                    Text('P.N: ${item.partNo.isEmpty ? "-" : item.partNo}',
                        style: TextStyle(fontSize: 12, color: muted(context))),
                    const SizedBox(height: 2),
                    Text(item.warehouse,
                        style: const TextStyle(
                            fontSize: 12,
                            fontWeight: FontWeight.w600,
                            color: Color(0xFF1565C0))),
                    const SizedBox(height: 4),
                    Text(
                        '${app.t('price')}: ${item.selling.toStringAsFixed(2)} ${app.t('etb')}',
                        style: const TextStyle(
                            fontSize: 12.5,
                            fontWeight: FontWeight.w700,
                            color: kRed)),
                  ],
                ),
              ),
              Column(
                crossAxisAlignment: CrossAxisAlignment.end,
                children: [
                  PopupMenuButton<String>(
                    padding: EdgeInsets.zero,
                    constraints: const BoxConstraints(),
                    icon: const Icon(Icons.more_horiz, size: 20),
                    onSelected: (v) async {
                      if (v == 'history') {
                        showItemHistory(context, item);
                      } else if (v == 'stock_in') {
                        final q = await showDialog<int>(
                          context: context,
                          builder: (_) => QtyDialog(
                              title: '${app.t('stock_in')} • ${item.name}'),
                        );
                        if (q != null && context.mounted) {
                          final err = await app.addStockIn(item, q);
                          if (context.mounted) {
                            toast(context, app.t(err ?? 'saved'));
                          }
                        }
                      } else if (v == 'delete') {
                        final ok = await confirmDialog(
                            context, app.t('confirm_delete'));
                        if (ok && context.mounted) {
                          final err = await app.deleteItem(item);
                          if (context.mounted) {
                            toast(context, app.t(err ?? 'saved'));
                          }
                        }
                      }
                    },
                    itemBuilder: (_) => [
                      PopupMenuItem(
                          value: 'history', child: Text(app.t('history'))),
                      if (canEdit)
                        PopupMenuItem(
                            value: 'stock_in', child: Text(app.t('stock_in'))),
                      if (canDelete)
                        PopupMenuItem(
                            value: 'delete',
                            child: Text(app.t('delete'),
                                style: const TextStyle(color: kRed))),
                    ],
                  ),
                  const SizedBox(height: 8),
                  Text('${app.t('remaining')}: ${item.remaining}',
                      style: const TextStyle(
                          fontWeight: FontWeight.w800, fontSize: 13.5)),
                  const SizedBox(height: 4),
                  StatusBadge(app.t(item.status), stockColor(item.status)),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }
}

// ============================================================================
// NEW ORDER TAB (Optional Price Supported)
// ============================================================================

class NewOrderTab extends StatefulWidget {
  const NewOrderTab({super.key});

  @override
  State<NewOrderTab> createState() => _NewOrderTabState();
}

class _NewOrderTabState extends State<NewOrderTab> {
  final _form = GlobalKey<FormState>();
  final _qty = TextEditingController();
  final _price = TextEditingController();
  final _cust = TextEditingController();
  final _phone = TextEditingController();
  final _sig = TextEditingController();
  String? _itemId;
  String _pay = 'Cash';
  bool _busy = false;

  @override
  void dispose() {
    _qty.dispose();
    _price.dispose();
    _cust.dispose();
    _phone.dispose();
    _sig.dispose();
    super.dispose();
  }

  double get _total =>
      (int.tryParse(_qty.text.trim()) ?? 0) * _num(_price.text);

  Future<void> _submit() async {
    final app = AppScope.of(context);
    if (_itemId == null) {
      toast(context, app.t('select_item'));
      return;
    }
    if (!_form.currentState!.validate()) return;
    final item = app.stock.where((s) => s.id == _itemId).firstOrNull;
    if (item == null) return;
    setState(() => _busy = true);
    final order = OrderRec(
      id: '',
      itemId: item.id,
      itemName: item.name,
      warehouse: item.warehouse,
      qty: int.parse(_qty.text.trim()),
      unitPrice: _num(_price.text),
      total: _total,
      payment: _pay,
      customer: _cust.text.trim(),
      phone: _phone.text.trim(),
      signature: _sig.text.trim(),
      status: 'Pending',
      createdAt: DateTime.now(),
      createdBy: app.role ?? '',
    );
    final err = await app.submitOrder(order);
    if (!mounted) return;
    setState(() => _busy = false);
    toast(context, app.t(err ?? 'order_saved'));
    if (err == null) {
      _qty.clear();
      _price.clear();
      _cust.clear();
      _phone.clear();
      _sig.clear();
      setState(() {
        _itemId = null;
        _pay = 'Cash';
      });
    }
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final items = app.stock.where((s) => s.remaining > 0).toList();
    if (_itemId != null && !items.any((s) => s.id == _itemId)) {
      _itemId = null;
    }
    final sel = items.where((s) => s.id == _itemId).firstOrNull;

    if (items.isEmpty) return Center(child: Text(app.t('no_stock_for_order')));

    return ListView(
      padding: const EdgeInsets.all(14),
      children: [
        Form(
          key: _form,
          child: Column(
            children: [
              DropdownButtonFormField<String>(
                value: _itemId,
                isExpanded: true,
                decoration: InputDecoration(labelText: app.t('select_item')),
                items: [
                  for (final s in items)
                    DropdownMenuItem(
                      value: s.id,
                      child: Text(
                          '${s.name} • ${s.warehouse} (${s.remaining})',
                          overflow: TextOverflow.ellipsis),
                    ),
                ],
                onChanged: (v) {
                  final it = items.where((s) => s.id == v).firstOrNull;
                  setState(() {
                    _itemId = v;
                    if (it != null && it.selling > 0) {
                      _price.text = it.selling == it.selling.roundToDouble()
                          ? it.selling.toStringAsFixed(0)
                          : it.selling.toString();
                    } else {
                      _price.clear();
                    }
                  });
                },
              ),
              const SizedBox(height: 10),
              Row(
                children: [
                  Expanded(
                    child: TextFormField(
                      controller: _qty,
                      keyboardType: TextInputType.number,
                      onChanged: (_) => setState(() {}),
                      decoration: InputDecoration(labelText: app.t('qty')),
                      validator: (v) {
                        final n = int.tryParse((v ?? '').trim());
                        if (n == null || n <= 0) return app.t('invalid_number');
                        if (sel != null && n > sel.remaining) {
                          return app.t('qty_exceeds');
                        }
                        return null;
                      },
                    ),
                  ),
                  const SizedBox(width: 10),
                  Expanded(
                    child: TextFormField(
                      controller: _price,
                      keyboardType:
                          const TextInputType.numberWithOptions(decimal: true),
                      onChanged: (_) => setState(() {}),
                      decoration:
                          InputDecoration(labelText: app.t('unit_price')),
                    ),
                  ),
                ],
              ),
              const SizedBox(height: 10),
              Card(
                margin: EdgeInsets.zero,
                color: kRed.withValues(alpha: 0.08),
                child: Padding(
                  padding: const EdgeInsets.all(14),
                  child: Row(
                    mainAxisAlignment: MainAxisAlignment.spaceBetween,
                    children: [
                      Text(app.t('total_amount'),
                          style: const TextStyle(fontWeight: FontWeight.w600)),
                      Text('${fmtMoney(_total)} ${app.t('etb')}',
                          style: const TextStyle(
                              fontSize: 19,
                              fontWeight: FontWeight.w800,
                              color: kRed)),
                    ],
                  ),
                ),
              ),
              const SizedBox(height: 10),
              DropdownButtonFormField<String>(
                value: _pay,
                decoration: InputDecoration(labelText: app.t('payment')),
                items: [
                  for (final p in kPayments)
                    DropdownMenuItem(value: p, child: Text(app.t(p))),
                ],
                onChanged: (v) => setState(() => _pay = v ?? _pay),
              ),
              const SizedBox(height: 10),
              TextFormField(
                controller: _cust,
                decoration: InputDecoration(labelText: app.t('customer_name')),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? app.t('required') : null,
              ),
              const SizedBox(height: 10),
              TextFormField(
                controller: _phone,
                keyboardType: TextInputType.phone,
                decoration: InputDecoration(labelText: app.t('phone')),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? app.t('required') : null,
              ),
              const SizedBox(height: 10),
              TextFormField(
                controller: _sig,
                decoration: InputDecoration(labelText: app.t('signature')),
                validator: (v) =>
                    (v == null || v.trim().isEmpty) ? app.t('required') : null,
              ),
              const SizedBox(height: 16),
              SizedBox(
                width: double.infinity,
                height: 50,
                child: FilledButton.icon(
                  onPressed: _busy ? null : _submit,
                  icon: _busy
                      ? const SizedBox(
                          width: 18,
                          height: 18,
                          child: CircularProgressIndicator(
                              strokeWidth: 2, color: Colors.white))
                      : const Icon(Icons.send),
                  label: Text(app.t('submit_order'),
                      style: const TextStyle(fontSize: 16)),
                ),
              ),
            ],
          ),
        ),
      ],
    );
  }
}

// ============================================================================
// ORDERS TAB & DISPATCH TAB
// ============================================================================

class OrderCard extends StatelessWidget {
  const OrderCard({super.key, required this.order, this.footer, this.menu});
  final OrderRec order;
  final Widget? footer;
  final Widget? menu;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final o = order;
    final dateStr = DateFormat('yyyy-MM-dd HH:mm').format(o.createdAt);
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(12),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Row(
              children: [
                Expanded(
                  child: Text(o.itemName,
                      style: const TextStyle(
                          fontWeight: FontWeight.bold, fontSize: 15)),
                ),
                StatusBadge(app.t(o.status), orderColor(o.status)),
                if (menu != null) menu!,
              ],
            ),
            const SizedBox(height: 4),
            Text('${app.t('customer')}: ${o.customer} • ${o.phone}'),
            const SizedBox(height: 2),
            Text(
              '${o.qty} × ${fmtMoney(o.unitPrice)} = ${fmtMoney(o.total)} ${app.t('etb')}',
              style: const TextStyle(
                  fontWeight: FontWeight.w800, color: kRed, fontSize: 14.5),
            ),
            Text('${o.warehouse} • ${app.t(o.payment)}',
                style: TextStyle(color: muted(context), fontSize: 12)),
            Text('$dateStr • ${app.t('created_by')} ${app.t('role_${o.createdBy}')}',
                style: TextStyle(color: muted(context), fontSize: 11.5)),
            if (footer != null) ...[const SizedBox(height: 8), footer!],
          ],
        ),
      ),
    );
  }
}

class OrdersTab extends StatefulWidget {
  const OrdersTab({super.key, required this.manage, required this.canReport});
  final bool manage;
  final bool canReport;

  @override
  State<OrdersTab> createState() => _OrdersTabState();
}

class _OrdersTabState extends State<OrdersTab> {
  String _filter = 'all';

  Future<void> _menu(OrderRec o, String v) async {
    final app = AppScope.of(context);
    String? err;
    if (v == '__delete') {
      final ok = await confirmDialog(context, app.t('confirm_delete'));
      if (!ok || !mounted) return;
      err = await app.deleteOrder(o);
    } else {
      err = await app.setOrderStatus(o, v);
    }
    if (!mounted) return;
    toast(context, app.t(err ?? 'saved'));
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final list = app.orders
        .where((o) => _filter == 'all' || o.status == _filter)
        .toList();
    return Column(
      children: [
        if (widget.canReport)
          Padding(
            padding: const EdgeInsets.fromLTRB(12, 8, 12, 0),
            child: Align(
              alignment: Alignment.centerRight,
              child: FilledButton.tonalIcon(
                onPressed: () => showReportDialog(context),
                icon: const Icon(Icons.picture_as_pdf),
                label: Text(app.t('report')),
              ),
            ),
          ),
        SizedBox(
          height: 46,
          child: ListView(
            scrollDirection: Axis.horizontal,
            padding: const EdgeInsets.symmetric(horizontal: 10),
            children: [
              for (final s in ['all', ...kOrderStatuses])
                Padding(
                  padding:
                      const EdgeInsets.symmetric(horizontal: 3, vertical: 6),
                  child: ChoiceChip(
                    label: Text(app.t(s), style: const TextStyle(fontSize: 12)),
                    selected: _filter == s,
                    onSelected: (_) => setState(() => _filter = s),
                  ),
                ),
            ],
          ),
        ),
        Expanded(
          child: RefreshIndicator(
            onRefresh: () => app.refresh(silent: true),
            child: list.isEmpty
                ? ListView(
                    physics: const AlwaysScrollableScrollPhysics(),
                    children: [
                      const SizedBox(height: 80),
                      Center(child: Text(app.t('no_orders'))),
                    ],
                  )
                : ListView.builder(
                    physics: const AlwaysScrollableScrollPhysics(),
                    padding: const EdgeInsets.only(bottom: 24),
                    itemCount: list.length,
                    itemBuilder: (_, i) {
                      final o = list[i];
                      return OrderCard(
                        order: o,
                        menu: widget.manage
                            ? PopupMenuButton<String>(
                                onSelected: (v) => _menu(o, v),
                                itemBuilder: (_) => [
                                  for (final s in kOrderStatuses)
                                    if (s != o.status)
                                      PopupMenuItem(
                                          value: s, child: Text(app.t(s))),
                                  PopupMenuItem(
                                      value: '__delete',
                                      child: Text(app.t('delete'),
                                          style: const TextStyle(color: kRed))),
                                ],
                              )
                            : null,
                      );
                    },
                  ),
          ),
        ),
      ],
    );
  }
}

class DispatchTab extends StatefulWidget {
  const DispatchTab({super.key});

  @override
  State<DispatchTab> createState() => _DispatchTabState();
}

class _DispatchTabState extends State<DispatchTab> {
  String? _busyId;

  Future<void> _act(OrderRec o, String status) async {
    if (_busyId != null) return;
    final app = AppScope.of(context);
    setState(() => _busyId = o.id);
    final err = await app.setOrderStatus(o, status);
    if (!mounted) return;
    setState(() => _busyId = null);
    toast(context, app.t(err ?? 'saved'));
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final list = app.orders
        .where((o) => o.status == 'Pending' || o.status == 'Approved')
        .toList()
      ..sort((a, b) => a.createdAt.compareTo(b.createdAt));

    return RefreshIndicator(
      onRefresh: () => app.refresh(silent: true),
      child: list.isEmpty
          ? ListView(
              physics: const AlwaysScrollableScrollPhysics(),
              children: [
                const SizedBox(height: 100),
                Center(child: Text(app.t('dispatch_empty'))),
              ],
            )
          : ListView.builder(
              physics: const AlwaysScrollableScrollPhysics(),
              padding: const EdgeInsets.only(top: 6, bottom: 24),
              itemCount: list.length,
              itemBuilder: (_, i) {
                final o = list[i];
                final busy = _busyId == o.id;
                return OrderCard(
                  order: o,
                  footer: busy
                      ? const SizedBox(
                          width: 22,
                          height: 22,
                          child: CircularProgressIndicator(strokeWidth: 2))
                      : Wrap(
                          spacing: 8,
                          children: [
                            if (o.status == 'Pending')
                              FilledButton.icon(
                                onPressed: () => _act(o, 'Approved'),
                                icon: const Icon(Icons.check, size: 18),
                                label: Text(app.t('approve')),
                              ),
                            if (o.status == 'Approved')
                              FilledButton.icon(
                                onPressed: () => _act(o, 'Dispatched'),
                                icon: const Icon(Icons.local_shipping, size: 18),
                                label: Text(app.t('mark_dispatched')),
                              ),
                            OutlinedButton.icon(
                              onPressed: () => _act(o, 'Rejected'),
                              style:
                                  OutlinedButton.styleFrom(foregroundColor: kRed),
                              icon: const Icon(Icons.close, size: 18),
                              label: Text(app.t('reject')),
                            ),
                          ],
                        ),
                );
              },
            ),
    );
  }
}

// ============================================================================
// DASHBOARD & SETTINGS
// ============================================================================

class DashboardTab extends StatelessWidget {
  const DashboardTab({super.key});

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final low = app.lowItems;
    return RefreshIndicator(
      onRefresh: () => app.refresh(silent: true),
      child: ListView(
        physics: const AlwaysScrollableScrollPhysics(),
        padding: const EdgeInsets.all(12),
        children: [
          GridView.count(
            crossAxisCount: 2,
            shrinkWrap: true,
            physics: const NeverScrollableScrollPhysics(),
            crossAxisSpacing: 10,
            mainAxisSpacing: 10,
            childAspectRatio: 1.4,
            children: [
              _kpi(context, Icons.payments_outlined,
                  '${fmtMoney(app.dispatchedTotal)} ETB', app.t('kpi_sales'),
                  const Color(0xFF2E7D32)),
              _kpi(context, Icons.receipt_long_outlined,
                  '${app.orders.length}', app.t('kpi_orders'),
                  const Color(0xFF1565C0)),
              _kpi(context, Icons.inventory_2_outlined,
                  '${app.stock.length}', app.t('kpi_items'), kRed),
              _kpi(context, Icons.warning_amber_rounded, '${low.length}',
                  app.t('kpi_low'), const Color(0xFFEF6C00)),
            ],
          ),
          const SizedBox(height: 14),
          Wrap(
            spacing: 10,
            runSpacing: 10,
            children: [
              FilledButton.icon(
                onPressed: () => showReportDialog(context),
                icon: const Icon(Icons.picture_as_pdf),
                label: Text(app.t('report')),
              ),
              OutlinedButton.icon(
                onPressed: () async {
                  final n = await showDialog<int>(
                    context: context,
                    builder: (_) => const ImportDialog(),
                  );
                  if (n != null && context.mounted) {
                    toast(context, '${app.t('imported')}: $n');
                  }
                },
                icon: const Icon(Icons.upload_file),
                label: Text(app.t('bulk_import')),
              ),
            ],
          ),
          if (low.isNotEmpty) ...[
            const SizedBox(height: 18),
            Text(app.t('low_list'),
                style:
                    const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
            const SizedBox(height: 6),
            for (final s in low.take(10))
              Card(
                margin: const EdgeInsets.symmetric(vertical: 4),
                child: ListTile(
                  dense: true,
                  leading: ItemThumb(photoB64: s.photoB64, size: 42),
                  title: Text(s.name,
                      style: const TextStyle(fontWeight: FontWeight.w600)),
                  subtitle: Text(s.warehouse),
                  trailing: StatusBadge('${app.t(s.status)} • ${s.remaining}',
                      stockColor(s.status)),
                  onTap: () => showItemHistory(context, s),
                ),
              ),
          ],
        ],
      ),
    );
  }

  Widget _kpi(
      BuildContext ctx, IconData ic, String val, String label, Color color) {
    return Card(
      margin: EdgeInsets.zero,
      child: Padding(
        padding: const EdgeInsets.all(12),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          mainAxisAlignment: MainAxisAlignment.spaceBetween,
          children: [
            Icon(ic, color: color, size: 22),
            FittedBox(
              fit: BoxFit.scaleDown,
              child: Text(val,
                  style: const TextStyle(
                      fontSize: 20, fontWeight: FontWeight.w800)),
            ),
            Text(label,
                maxLines: 2,
                overflow: TextOverflow.ellipsis,
                style: TextStyle(color: muted(ctx), fontSize: 11.5)),
          ],
        ),
      ),
    );
  }
}

class SettingsTab extends StatelessWidget {
  const SettingsTab({super.key});

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return ListView(
      padding: const EdgeInsets.all(12),
      children: [
        Padding(
          padding: const EdgeInsets.fromLTRB(4, 4, 4, 8),
          child: Text(app.t('change_pins'),
              style:
                  const TextStyle(fontWeight: FontWeight.bold, fontSize: 16)),
        ),
        for (final r in const ['admin', 'sales', 'store']) _PinRow(role: r),
      ],
    );
  }
}

class _PinRow extends StatefulWidget {
  const _PinRow({required this.role});
  final String role;

  @override
  State<_PinRow> createState() => _PinRowState();
}

class _PinRowState extends State<_PinRow> {
  final _c = TextEditingController();
  bool _busy = false;

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return Card(
      margin: const EdgeInsets.symmetric(vertical: 5),
      child: Padding(
        padding: const EdgeInsets.all(12),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Text(app.t('role_${widget.role}'),
                style: const TextStyle(fontWeight: FontWeight.w700)),
            const SizedBox(height: 8),
            Row(
              children: [
                Expanded(
                  child: TextField(
                    controller: _c,
                    obscureText: true,
                    maxLength: 4,
                    keyboardType: TextInputType.number,
                    inputFormatters: [FilteringTextInputFormatter.digitsOnly],
                    decoration: InputDecoration(
                        labelText: app.t('new_pin'), counterText: ''),
                  ),
                ),
                const SizedBox(width: 10),
                FilledButton(
                  onPressed: _busy
                      ? null
                      : () async {
                          final pin = _c.text.trim();
                          if (pin.length != 4) {
                            toast(context, app.t('pin_len'));
                            return;
                          }
                          setState(() => _busy = true);
                          final err = await app.changePin(widget.role, pin);
                          if (!mounted) return;
                          setState(() => _busy = false);
                          if (err == null) _c.clear();
                          toast(context, app.t(err ?? 'pin_saved'));
                        },
                  child: Text(app.t('save')),
                ),
              ],
            ),
          ],
        ),
      ),
    );
  }
}

// ============================================================================
// BULK IMPORT DIALOG (Excel .xlsx / .xls / .csv File Picker + Paste)
// ============================================================================

class ImportDialog extends StatefulWidget {
  const ImportDialog({super.key});

  @override
  State<ImportDialog> createState() => _ImportDialogState();
}

class _ImportDialogState extends State<ImportDialog> {
  final _c = TextEditingController();
  bool _busy = false;
  String? _err;

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  Future<void> _pickFile() async {
    final app = AppScope.of(context);
    setState(() {
      _busy = true;
      _err = null;
    });
    try {
      final res = await FilePicker.platform.pickFiles(
        type: FileType.custom,
        allowedExtensions: ['xlsx', 'xls', 'csv'],
        withData: true,
      );
      if (res == null || res.files.isEmpty) {
        if (mounted) setState(() => _busy = false);
        return;
      }
      final f = res.files.first;
      final ext = (f.extension ?? '').toLowerCase();
      Uint8List? bytes = f.bytes;
      if (bytes == null && f.path != null) {
        bytes = await File(f.path!).readAsBytes();
      }
      if (bytes == null) throw Exception('No file data');
      int count;
      if (ext == 'csv') {
        count = await app.bulkImportCsv(utf8.decode(bytes, allowMalformed: true));
      } else {
        count = await app.bulkImportExcelBytes(bytes);
      }
      if (!mounted) return;
      Navigator.pop(context, count);
    } catch (_) {
      if (!mounted) return;
      setState(() {
        _busy = false;
        _err = app.t('import_fail');
      });
    }
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return AlertDialog(
      title: Text(app.t('bulk_import')),
      content: SizedBox(
        width: double.maxFinite,
        child: SingleChildScrollView(
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              FilledButton.icon(
                onPressed: _busy ? null : _pickFile,
                icon: _busy
                    ? const SizedBox(
                        width: 18,
                        height: 18,
                        child: CircularProgressIndicator(
                            strokeWidth: 2, color: Colors.white))
                    : const Icon(Icons.upload_file),
                label: Text(app.t('pick_file')),
              ),
              const SizedBox(height: 12),
              Text(app.t('or_paste'),
                  style: TextStyle(fontSize: 12, color: muted(context))),
              const SizedBox(height: 4),
              Text(app.t('csv_hint'),
                  style: TextStyle(fontSize: 11, color: muted(context))),
              const SizedBox(height: 8),
              TextField(
                controller: _c,
                minLines: 4,
                maxLines: 7,
                decoration: const InputDecoration(
                    hintText:
                        'r410 13.6kg SWK, R410A, SWK, Furi (Warehouse), 20, 0, 0, A1'),
              ),
              Align(
                alignment: Alignment.centerLeft,
                child: TextButton.icon(
                  onPressed: _busy
                      ? null
                      : () async {
                          final d = await Clipboard.getData('text/plain');
                          if (d?.text != null && mounted) {
                            setState(() => _c.text = d!.text!);
                          }
                        },
                  icon: const Icon(Icons.paste, size: 18),
                  label: Text(app.t('paste')),
                ),
              ),
              if (_err != null)
                Text(_err!, style: const TextStyle(color: kRed, fontSize: 12)),
            ],
          ),
        ),
      ),
      actions: [
        TextButton(
            onPressed: _busy ? null : () => Navigator.pop(context),
            child: Text(app.t('cancel'))),
        FilledButton(
          onPressed: _busy
              ? null
              : () async {
                  setState(() {
                    _busy = true;
                    _err = null;
                  });
                  try {
                    final n = await app.bulkImportCsv(_c.text);
                    if (mounted) Navigator.pop(context, n);
                  } catch (_) {
                    if (mounted) {
                      setState(() {
                        _busy = false;
                        _err = app.t('import_fail');
                      });
                    }
                  }
                },
          child: Text(app.t('import_btn')),
        ),
      ],
    );
  }
}

// ============================================================================
// DATE-FILTERED REPORT (Branded PDF Export + Copy Summary)
// ============================================================================

String buildReportSummary(
    AppState app, List<OrderRec> list, DateTime from, DateTime to) {
  final df = DateFormat('yyyy-MM-dd');
  final dispatched = list.where((o) => o.status == 'Dispatched').toList();
  final total = dispatched.fold<double>(0, (s, o) => s + o.total);
  final b = StringBuffer()
    ..writeln('COOL DAY - ${app.t('report')}')
    ..writeln('${app.t('period')}: ${df.format(from)} -> ${df.format(to)}')
    ..writeln('${app.t('orders_count')}: ${list.length}')
    ..writeln('${app.t('Dispatched')}: ${dispatched.length}')
    ..writeln('${app.t('total_dispatched')}: ${fmtMoney(total)} ETB')
    ..writeln('----------------------------');
  for (var i = 0; i < list.length; i++) {
    final o = list[i];
    b.writeln(
        '${i + 1}. ${o.itemName} x${o.qty} | ${o.customer} | ${fmtMoney(o.total)} ETB | ${o.status} | ${df.format(o.createdAt)}');
  }
  return b.toString();
}

Future<void> showReportDialog(BuildContext context) async {
  final app = AppScope.of(context);
  final df = DateFormat('yyyy-MM-dd');
  var from = DateTime.now().subtract(const Duration(days: 30));
  var to = DateTime.now();

  final go = await showDialog<bool>(
    context: context,
    builder: (dctx) => StatefulBuilder(
      builder: (c, setS) => AlertDialog(
        title: Text(app.t('report')),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            ListTile(
              contentPadding: EdgeInsets.zero,
              leading: const Icon(Icons.calendar_today, color: kRed),
              title: Text(app.t('from_date')),
              subtitle: Text(df.format(from)),
              onTap: () async {
                final d = await showDatePicker(
                    context: c,
                    initialDate: from,
                    firstDate: DateTime(2020),
                    lastDate: DateTime(2100));
                if (d != null) setS(() => from = d);
              },
            ),
            ListTile(
              contentPadding: EdgeInsets.zero,
              leading: const Icon(Icons.event, color: kRed),
              title: Text(app.t('to_date')),
              subtitle: Text(df.format(to)),
              onTap: () async {
                final d = await showDatePicker(
                    context: c,
                    initialDate: to,
                    firstDate: DateTime(2020),
                    lastDate: DateTime(2100));
                if (d != null) setS(() => to = d);
              },
            ),
          ],
        ),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(dctx, false),
              child: Text(app.t('cancel'))),
          FilledButton(
              onPressed: () => Navigator.pop(dctx, true),
              child: Text(app.t('generate'))),
        ],
      ),
    ),
  );

  if (go != true || !context.mounted) return;
  final start = DateTime(from.year, from.month, from.day);
  final end = DateTime(to.year, to.month, to.day).add(const Duration(days: 1));
  if (!end.isAfter(start)) {
    toast(context, app.t('bad_range'));
    return;
  }
  final filtered = app.orders
      .where((o) => !o.createdAt.isBefore(start) && o.createdAt.isBefore(end))
      .toList();

  await showModalBottomSheet<void>(
    context: context,
    isScrollControlled: true,
    useSafeArea: true,
    backgroundColor: Colors.transparent,
    builder: (_) => ReportSheet(orders: filtered, from: from, to: to),
  );
}

class ReportSheet extends StatefulWidget {
  const ReportSheet(
      {super.key,
      required this.orders,
      required this.from,
      required this.to});
  final List<OrderRec> orders;
  final DateTime from;
  final DateTime to;

  @override
  State<ReportSheet> createState() => _ReportSheetState();
}

class _ReportSheetState extends State<ReportSheet> {
  bool _copied = false;
  bool _busyPdf = false;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final df = DateFormat('yyyy-MM-dd');
    final dispatchedTotal = widget.orders
        .where((o) => o.status == 'Dispatched')
        .fold<double>(0, (s, o) => s + o.total);

    return DraggableScrollableSheet(
      initialChildSize: 0.72,
      minChildSize: 0.4,
      maxChildSize: 0.95,
      expand: false,
      builder: (ctx, scroll) => Container(
        decoration: BoxDecoration(
          color: Theme.of(ctx).colorScheme.surface,
          borderRadius: const BorderRadius.vertical(top: Radius.circular(20)),
        ),
        child: ListView(
          controller: scroll,
          padding: const EdgeInsets.only(bottom: 24),
          children: [
            Center(
              child: Container(
                margin: const EdgeInsets.only(top: 10, bottom: 8),
                width: 42,
                height: 4,
                decoration: BoxDecoration(
                    color: muted(ctx), borderRadius: BorderRadius.circular(2)),
              ),
            ),
            Padding(
              padding: const EdgeInsets.symmetric(horizontal: 16),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Text(app.t('report'),
                      style: const TextStyle(
                          fontSize: 20, fontWeight: FontWeight.w800)),
                  Text('${df.format(widget.from)}  →  ${df.format(widget.to)}',
                      style: TextStyle(color: muted(ctx))),
                  const SizedBox(height: 12),
                  Container(
                    width: double.infinity,
                    padding: const EdgeInsets.all(14),
                    decoration: BoxDecoration(
                      color: kRed.withValues(alpha: 0.1),
                      borderRadius: BorderRadius.circular(12),
                    ),
                    child: Column(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                        Text(app.t('total_dispatched'),
                            style:
                                const TextStyle(fontWeight: FontWeight.w600)),
                        Text('${fmtMoney(dispatchedTotal)} ETB',
                            style: const TextStyle(
                                fontSize: 24,
                                fontWeight: FontWeight.w800,
                                color: kRed)),
                        Text('${app.t('orders_count')}: ${widget.orders.length}'),
                      ],
                    ),
                  ),
                  const SizedBox(height: 12),
                  SizedBox(
                    width: double.infinity,
                    child: FilledButton.icon(
                      onPressed: _busyPdf
                          ? null
                          : () async {
                              setState(() => _busyPdf = true);
                              await exportOrdersPdf(
                                  app: app,
                                  orders: widget.orders,
                                  from: widget.from,
                                  to: widget.to);
                              if (mounted) setState(() => _busyPdf = false);
                            },
                      icon: _busyPdf
                          ? const SizedBox(
                              width: 18,
                              height: 18,
                              child: CircularProgressIndicator(
                                  strokeWidth: 2, color: Colors.white))
                          : const Icon(Icons.picture_as_pdf),
                      label: Text(app.t('export_pdf')),
                    ),
                  ),
                  const SizedBox(height: 8),
                  SizedBox(
                    width: double.infinity,
                    child: OutlinedButton.icon(
                      onPressed: () async {
                        final text = buildReportSummary(
                            app, widget.orders, widget.from, widget.to);
                        await Clipboard.setData(ClipboardData(text: text));
                        if (!mounted) return;
                        setState(() => _copied = true);
                        if (ctx.mounted) toast(ctx, app.t('copied'));
                      },
                      icon: Icon(_copied ? Icons.check : Icons.copy),
                      label: Text(
                          _copied ? app.t('copied') : app.t('copy_summary')),
                    ),
                  ),
                  const SizedBox(height: 8),
                ],
              ),
            ),
            if (widget.orders.isEmpty)
              Padding(
                padding: const EdgeInsets.all(32),
                child: Center(child: Text(app.t('no_orders'))),
              ),
            for (final o in widget.orders) OrderCard(order: o),
          ],
        ),
      ),
    );
  }
}
