// Cool Day Ethiopia - Store Order (stock_dispatch_app)
// Single self-contained Flutter file.
// Dynamic Branches (Warehouses & Shops), Dynamic Users & Permissions,
// Bulk Delete by Branch, Fast Search Orders, Transfer to Branch,
// 7-Day Color-Coded Notifications, Ethiopian Calendar, PDF & Excel Export.

import 'dart:async';
import 'dart:convert';
import 'dart:io';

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

// ============================================================================
// CONSTANTS
// ============================================================================

const String kDb = 'https://moha-cbdcc-default-rtdb.firebaseio.com';
const Color kRed = Color(0xFFD32F2F);
const int kLowStock = 5;

const List<String> kPayments = ['Cash', 'Bank Transfer', 'Credit', 'Cheque'];
const List<String> kOrderStatuses = [
  'Pending',
  'Approved',
  'Rejected',
  'Dispatched',
];

const List<String> kEthMonths = [
  'መስከረም',
  'ጥቅምት',
  'ኅዳር',
  'ታኅሣሥ',
  'ጥር',
  'የካቲት',
  'መጋቢት',
  'ሚያዝያ',
  'ግንቦት',
  'ሰኔ',
  'ሐምሌ',
  'ነሐሴ',
  'ጳጉሜን',
];

// ============================================================================
// ETHIOPIAN CALENDAR CONVERTER
// ============================================================================

String formatEthDate(DateTime dt, {bool withTime = true}) {
  final l = dt.toLocal();
  final y = l.year;
  final m = l.month;
  final d = l.day;

  final a = (14 - m) ~/ 12;
  final yr = y + 4800 - a;
  final mn = m + 12 * a - 3;
  final jdn = d +
      ((153 * mn + 2) ~/ 5) +
      365 * yr +
      (yr ~/ 4) -
      (yr ~/ 100) +
      (yr ~/ 400) -
      32045;

  final r = (jdn - 1723856) % 1461;
  final n = (r % 365) + 365 * (r ~/ 1460);
  final ethYear =
      4 * ((jdn - 1723856) ~/ 1461) + (r ~/ 365) - (r ~/ 1460);
  final ethMonth = (n ~/ 30) + 1;
  final ethDay = (n % 30) + 1;

  final monthName =
      (ethMonth >= 1 && ethMonth <= 13) ? kEthMonths[ethMonth - 1] : '$ethMonth';
  final datePart = '$monthName $ethDay, $ethYear';
  if (!withTime) return datePart;
  final timePart = DateFormat('hh:mm a').format(l);
  return '$datePart $timePart';
}

String _timeAgo(DateTime dt) {
  final diff = DateTime.now().difference(dt);
  if (diff.inSeconds < 60) return 'Just now';
  if (diff.inMinutes < 60) return '${diff.inMinutes}m ago';
  if (diff.inHours < 24) return '${diff.inHours}h ago';
  return '${diff.inDays}d ago';
}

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
  'role_store': ['መጋዘን ጠባቂ', 'Stock Keeper'],
  'tab_home': ['ዋና', 'Home'],
  'tab_warehouse': ['መጋዘን', 'Warehouse'],
  'tab_shop': ['ሱቅ', 'Shop'],
  'tab_orders': ['ትዕዛዞች', 'Orders'],
  'tab_new_order': ['አዲስ ትዕዛዝ', 'New Order'],
  'tab_dispatch': ['የመላኪያ ዝርዝር', 'Dispatch'],
  'tab_profile': ['ፕሮፋይል', 'Profile'],
  'search': ['በስም፣ P.N ወይም ብራንድ ፈልግ...', 'Search name, P.N or brand...'],
  'search_2_hint': ['ቢያንስ 2 ፊደል ይጻፉ...', 'Type at least 2 letters...'],
  'all': ['ሁሉም', 'All'],
  'shop': ['ሱቅ', 'Shop'],
  'warehouse_type': ['መጋዘን', 'Warehouse'],
  'in_warehouse': ['በመጋዘን', 'In Warehouse'],
  'in_shop': ['በሱቅ', 'In Shop'],
  'low_stock_reminder': ['እያለቁ ያሉ (Low Stock)', 'Low Stock Reminder'],
  'In Stock': ['በክምችት አለ', 'In Stock'],
  'Low Stock Alert': ['ዝቅተኛ ክምችት', 'Low Stock'],
  'Out of Stock': ['አልቋል', 'Out of Stock'],
  'remaining': ['ቀሪ', 'Qty'],
  'price': ['ዋጋ', 'Price'],
  'purchase_price': ['የግዢ ዋጋ (Optional)', 'Purchase Price (Optional)'],
  'selling_price': ['የመሸጫ ዋጋ (Optional)', 'Selling Price (Optional)'],
  'location': ['ቦታ / መደርደሪያ (ለምሳሌ G6)', 'Location (e.g. G6)'],
  'supplier': ['አቅራቢ (Supplier)', 'Supplier'],
  'branch': ['መጋዘን / ሱቅ', 'Branch'],
  'stock_in': ['ክምችት ጨምር (Stock In)', 'Stock In'],
  'stock_out': ['ክምችት ቀንስ (Stock Out)', 'Stock Out'],
  'transfer_branch': ['ወደ ሌላ ቦታ አዛውር', 'Transfer to Branch'],
  'from_branch': ['ከየት (From)', 'From Branch'],
  'to_branch': ['ወዴት (To)', 'To Branch'],
  'pad_note': ['ፓድ ቁጥር / ማስታወሻ (Optional)', 'Pad number / Note (Optional)'],
  'transfer_done': ['በተሳካ ሁኔታ ተዛውሯል', 'Transferred successfully'],
  'same_branch': ['ተመሳሳይ ቦታ መምረጥ አይቻልም', 'Cannot transfer to same branch'],
  'delete': ['ሰርዝ', 'Delete'],
  'delete_all_items': ['የዚህን ቦታ ዕቃዎች በሙሉ ሰርዝ', 'Delete all items in branch'],
  'branch_cleared': ['የቦታው ዕቃዎች በሙሉ ተሰርዘዋል', 'All branch items deleted'],
  'add_product': ['ምርት ጨምር', 'Add Product'],
  'add_and_back': ['ጨምር እና ተመለስ', 'Add and go back'],
  'item_image': ['የዕቃ ፎቶ', 'Item image'],
  'camera': ['ካሜራ', 'Camera'],
  'gallery': ['ጋለሪ', 'Gallery'],
  'remove_photo': ['ፎቶ አጥፋ', 'Remove photo'],
  'show_all_opt': ['ሁሉንም አሳይ (Optional)', 'Show all (Optional)'],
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
  'unit_price': ['የተሸጠበት ዋጋ (Optional)', 'Unit Price (Optional)'],
  'total_amount': ['ጠቅላላ መጠን', 'Total Amount'],
  'payment': ['የክፍያ ሁኔታ', 'Payment Status'],
  'Cash': ['ጥሬ ገንዘብ', 'Cash'],
  'Bank Transfer': ['ባንክ ትራንስፈር', 'Bank Transfer'],
  'Credit': ['ዱቤ', 'Credit'],
  'Cheque': ['ቼክ', 'Cheque'],
  'customer_name': ['የገዢ ስም (Customer Name)', 'Customer Name'],
  'customer': ['ደንበኛ', 'Customer'],
  'phone': ['ስልክ ቁጥር', 'Phone Number'],
  'signature': ['ዲጂታል ፊርማ (ሙሉ ስም)', 'Digital Signature'],
  'submit_order': ['ትዕዛዝ ላክ', 'Submit Order'],
  'qty_exceeds': ['ብዛቱ ከቀሪው ክምችት ይበልጣል', 'Quantity exceeds remaining stock'],
  'required': ['ያስፈልጋል', 'Required'],
  'invalid_number': ['ትክክለኛ ቁጥር ያስገቡ', 'Invalid number'],
  'order_saved': ['ትዕዛዝ ተልኳል', 'Order submitted'],
  'no_items': ['ምንም አልተገኘም', 'Nothing found'],
  'no_orders': ['ትዕዛዝ የለም', 'No orders'],
  'dispatch_empty': ['የሚላክ ትዕዛዝ የለም', 'No orders waiting'],
  'Pending': ['በመጠባበቅ ላይ', 'Pending'],
  'Approved': ['ጸድቋል', 'Approved'],
  'Rejected': ['ውድቅ ተደርጓል', 'Rejected'],
  'Dispatched': ['ተልኳል', 'Dispatched'],
  'approve': ['አጽድቅ', 'Approve'],
  'reject': ['ውድቅ አድርግ', 'Reject'],
  'mark_dispatched': ['እንደተላከ ምልክት አድርግ', 'Mark Dispatched'],
  'insufficient': ['ለመላክ በቂ ክምችት የለም', 'Not enough stock'],
  'kpi_sales': ['ጠቅላላ የተላከ ሽያጭ', 'Dispatched Sales'],
  'kpi_orders': ['ጠቅላላ ትዕዛዞች', 'Total Orders'],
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
  'no_history': ['ለዚህ ዕቃ ገና እንቅስቃሴ የለም', 'No history yet for this item'],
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
    'ቅርጸት: Name, PartNo, Brand, Branch, Qty, PurchasePrice, SellingPrice, Location',
    'Format: Name, PartNo, Brand, Branch, Qty, PurchasePrice, SellingPrice, Location'
  ],
  'paste': ['ከክሊፕቦርድ ለጥፍ', 'Paste from clipboard'],
  'import_btn': ['አስገባ', 'Import'],
  'imported': ['የገቡ ምርቶች', 'Imported items'],
  'import_fail': ['ፋይሉን ማንበብ አልተቻለም', 'Could not import file'],
  'user_mgmt': ['የተጠቃሚዎች አስተዳደር', 'User Management'],
  'my_branches': ['መጋዘኖች እና ሱቆች', 'My Branches'],
  'add_branch': ['አዲስ ቦታ ጨምር', 'Add Branch'],
  'edit_branch': ['ቦታ አስተካክል', 'Edit Branch'],
  'branch_name': ['የመጋዘን / ሱቅ ስም', 'Branch Name'],
  'branch_type': ['ዓይነት', 'Type'],
  'add_user': ['አዲስ ተጠቃሚ ጨምር', 'Add New User'],
  'edit_user': ['ተጠቃሚ አስተካክል', 'Edit User'],
  'full_name': ['ሙሉ ስም', 'Full Name'],
  'pin_code': ['4-አሃዝ ፒን (Password)', '4-digit PIN'],
  'pin_taken': ['ይህ ፒን በሌላ ሰው ተይዟል', 'This PIN is already in use'],
  'pin_len': ['ፒን 4 አሃዝ መሆን አለበት', 'PIN must be 4 digits'],
  'role': ['ሚና (Role)', 'Role'],
  'permissions': ['ፍቃዶች (Permissions)', 'Permissions'],
  'perm_order': ['ትዕዛዝ ማዘዝ ይችላል', 'Can create orders'],
  'perm_add': ['አዲስ ዕቃ መጨመር ይችላል', 'Can add items'],
  'perm_stock_in': ['Stock In ማድረግ ይችላል', 'Can Stock In'],
  'perm_stock_out': ['Stock Out ማድረግ ይችላል', 'Can Stock Out'],
  'perm_transfer': ['ወደ ሌላ ቦታ ማዛወር (Transfer)', 'Can Transfer to Branch'],
  'perm_delete': ['ዕቃ መሰረዝ ይችላል', 'Can delete items'],
  'perm_report': ['ሪፖርት ማውጣት ይችላል', 'Can export reports'],
  'branches_access': [
    'የተመደበበት ቦታ (ባዶ ከሆነ ሁሉንም ያያል)',
    'Allowed Branches (empty = all)'
  ],
  'all_branches': ['ሁሉም መጋዘኖችና ሱቆች', 'All Branches'],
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

class Branch {
  Branch({
    required this.id,
    required this.name,
    required this.type, // 'warehouse' | 'shop'
  });

  String id;
  String name;
  String type;

  bool get isShop => type == 'shop';
  bool get isWarehouse => type != 'shop';

  factory Branch.fromMap(String id, Map m) => Branch(
        id: id,
        name: _str(m['name']),
        type: _str(m['type']) == 'shop' ? 'shop' : 'warehouse',
      );

  Map<String, dynamic> toMap() => {
        'name': name,
        'type': type,
      };
}

List<Branch> _defaultBranches() => [
      Branch(id: 'b_store1', name: 'ስቶር 1 (መስጊድ)', type: 'warehouse'),
      Branch(id: 'b_store2', name: 'ስቶር 2 (መስጊድ)', type: 'warehouse'),
      Branch(id: 'b_store3', name: 'ስቶር 3 (መስጊድ — ፉሪ)', type: 'warehouse'),
      Branch(id: 'b_shop1', name: 'ሾፕ 1 (Cool Day)', type: 'shop'),
      Branch(
          id: 'b_shop2', name: 'ሾፕ 2 (Cool Day HVAC Technology)', type: 'shop'),
    ];

class AppUser {
  AppUser({
    required this.id,
    required this.name,
    required this.pin,
    required this.role,
    this.phone = '',
    this.branches = const [],
    this.canOrder = true,
    this.canAddItem = false,
    this.canStockIn = false,
    this.canStockOut = false,
    this.canTransfer = false,
    this.canDelete = false,
    this.canReport = false,
  });

  String id;
  String name;
  String pin;
  String role;
  String phone;
  List<String> branches;
  bool canOrder;
  bool canAddItem;
  bool canStockIn;
  bool canStockOut;
  bool canTransfer;
  bool canDelete;
  bool canReport;

  bool get isAdmin => role == 'admin';

  bool canSeeBranch(String wh) =>
      isAdmin || branches.isEmpty || branches.contains(wh);

  factory AppUser.fromMap(String id, Map m) {
    final role = _str(m['role']).isEmpty ? 'sales' : _str(m['role']);
    final isAdm = role == 'admin';
    final rawBranches = m['branches'];
    final bl = <String>[];
    if (rawBranches is List) {
      for (final b in rawBranches) {
        final s = _str(b).trim();
        if (s.isNotEmpty) bl.add(s);
      }
    }
    bool b(String k, bool fallback) =>
        m.containsKey(k) ? (m[k] == true) : fallback;
    return AppUser(
      id: id,
      name: _str(m['name']).isEmpty ? role : _str(m['name']),
      pin: _str(m['pin']),
      role: role,
      phone: _str(m['phone']),
      branches: bl,
      canOrder: isAdm || b('can_order', role == 'sales'),
      canAddItem: isAdm || b('can_add_item', role == 'store'),
      canStockIn: isAdm || b('can_stock_in', role == 'store'),
      canStockOut: isAdm || b('can_stock_out', role == 'store'),
      canTransfer: isAdm || b('can_transfer', role == 'store'),
      canDelete: isAdm || b('can_delete', false),
      canReport: isAdm || b('can_report', false),
    );
  }

  Map<String, dynamic> toMap() => {
        'name': name,
        'pin': pin,
        'role': role,
        'phone': phone,
        'branches': branches,
        'can_order': canOrder,
        'can_add_item': canAddItem,
        'can_stock_in': canStockIn,
        'can_stock_out': canStockOut,
        'can_transfer': canTransfer,
        'can_delete': canDelete,
        'can_report': canReport,
      };
}

List<AppUser> _defaultUsers() => [
      AppUser(
        id: 'u_admin',
        name: 'መሀመድ አህመድ',
        pin: '1234',
        role: 'admin',
        canOrder: true,
        canAddItem: true,
        canStockIn: true,
        canStockOut: true,
        canTransfer: true,
        canDelete: true,
        canReport: true,
      ),
      AppUser(
        id: 'u_sales',
        name: 'ነጃት ሪድዋን',
        pin: '2222',
        role: 'sales',
        canOrder: true,
      ),
      AppUser(
        id: 'u_store',
        name: 'ነኢማ ሚፍታህ',
        pin: '3333',
        role: 'store',
        canAddItem: true,
        canStockIn: true,
        canStockOut: true,
        canTransfer: true,
      ),
    ];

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
        warehouse: _str(m['warehouse']),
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
    this.createdByName = '',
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
  String createdByName;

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
        createdByName: _str(m['created_by_name']),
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
        'created_by_name': createdByName,
      };
}

class HistoryRec {
  HistoryRec({
    required this.id,
    required this.itemId,
    required this.itemName,
    required this.type,
    required this.qty,
    required this.beforeQty,
    required this.afterQty,
    required this.fromBranch,
    required this.toBranch,
    required this.byName,
    required this.byRole,
    required this.note,
    required this.createdAt,
  });

  String id;
  String itemId;
  String itemName;
  String type;
  int qty;
  int beforeQty;
  int afterQty;
  String fromBranch;
  String toBranch;
  String byName;
  String byRole;
  String note;
  DateTime createdAt;

  factory HistoryRec.fromMap(String id, Map m) => HistoryRec(
        id: id,
        itemId: _str(m['item_id']),
        itemName: _str(m['item_name']),
        type: _str(m['type']),
        qty: _int(m['qty']),
        beforeQty: _int(m['before_qty']),
        afterQty: _int(m['after_qty']),
        fromBranch: _str(m['from_branch']),
        toBranch: _str(m['to_branch']),
        byName: _str(m['by_name']),
        byRole: _str(m['by_role']),
        note: _str(m['note']),
        createdAt: (DateTime.tryParse(_str(m['created_at'])) ??
                DateTime.fromMillisecondsSinceEpoch(0))
            .toLocal(),
      );

  Map<String, dynamic> toMap() => {
        'item_id': itemId,
        'item_name': itemName,
        'type': type,
        'qty': qty,
        'before_qty': beforeQty,
        'after_qty': afterQty,
        'from_branch': fromBranch,
        'to_branch': toBranch,
        'by_name': byName,
        'by_role': byRole,
        'note': note,
        'created_at': createdAt.toUtc().toIso8601String(),
      };
}

class AppNotif {
  AppNotif({
    required this.id,
    required this.type,
    required this.title,
    required this.message,
    required this.targetRole,
    required this.createdAt,
  });

  String id;
  String type;
  String title;
  String message;
  String targetRole;
  DateTime createdAt;

  factory AppNotif.fromMap(String id, Map m) => AppNotif(
        id: id,
        type: _str(m['type']),
        title: _str(m['title']),
        message: _str(m['message']),
        targetRole: _str(m['target_role']).isEmpty
            ? 'admin'
            : _str(m['target_role']),
        createdAt: (DateTime.tryParse(_str(m['created_at'])) ??
                DateTime.fromMillisecondsSinceEpoch(0))
            .toLocal(),
      );

  Map<String, dynamic> toMap() => {
        'type': type,
        'title': title,
        'message': message,
        'target_role': targetRole,
        'created_at': createdAt.toUtc().toIso8601String(),
      };
}

Color notifColor(String type) {
  switch (type) {
    case 'approved':
    case 'dispatched':
      return const Color(0xFF2E7D32); // Green ✓
    case 'order':
    case 'processing':
      return const Color(0xFF1565C0); // Blue processing
    case 'rejected':
    case 'stock_out':
      return const Color(0xFFC62828);
    default:
      return const Color(0xFFEF6C00); // Amber/Orange
  }
}

// ============================================================================
// APP STATE
// ============================================================================

class AppState extends ChangeNotifier {
  String lang = 'am';
  bool dark = false;
  AppUser? currentUser;
  bool online = true;
  bool loading = false;

  List<Branch> branches = _defaultBranches();
  List<AppUser> users = _defaultUsers();
  List<StockItem> stock = [];
  List<OrderRec> orders = [];
  List<HistoryRec> history = [];
  List<AppNotif> notifications = [];
  DateTime? lastSeenNotifAt;
  String? _lastAlertId;
  AppNotif? activeBanner;

  Timer? _timer;
  bool _refreshing = false;

  static const Duration _timeout = Duration(seconds: 15);

  String? get role => currentUser?.role;

  List<String> get branchNames => branches.map((b) => b.name).toList();
  List<Branch> get warehouseBranches =>
      branches.where((b) => b.isWarehouse).toList();
  List<Branch> get shopBranches => branches.where((b) => b.isShop).toList();

  bool isShopName(String name) =>
      shopBranches.any((b) => b.name == name);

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

  List<StockItem> get visibleStock {
    final u = currentUser;
    if (u == null || u.isAdmin || u.branches.isEmpty) return stock;
    return stock.where((s) => u.branches.contains(s.warehouse)).toList();
  }

  List<StockItem> get lowWarehouseItems => visibleStock
      .where((s) => !isShopName(s.warehouse) && s.remaining <= kLowStock)
      .toList();

  List<StockItem> get lowShopItems => visibleStock
      .where((s) => isShopName(s.warehouse) && s.remaining <= kLowStock)
      .toList();

  double get dispatchedTotal => orders
      .where((o) => o.status == 'Dispatched')
      .fold<double>(0, (s, o) => s + o.total);

  List<AppNotif> get myNotifications {
    final u = currentUser;
    if (u == null) return [];
    final cutoff = DateTime.now().subtract(const Duration(days: 7));
    return notifications
        .where((n) =>
            n.createdAt.isAfter(cutoff) &&
            (u.isAdmin || n.targetRole == 'all' || n.targetRole == u.role))
        .toList();
  }

  int get unreadNotifCount {
    final seen = lastSeenNotifAt;
    if (seen == null) return myNotifications.length;
    return myNotifications.where((n) => n.createdAt.isAfter(seen)).length;
  }

  void markNotifsRead() {
    lastSeenNotifAt = DateTime.now();
    activeBanner = null;
    notifyListeners();
  }

  void dismissBanner() {
    activeBanner = null;
    notifyListeners();
  }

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

  List<Branch> _parseBranches(dynamic d) {
    final out = <Branch>[];
    for (final e in _entries(d)) {
      out.add(Branch.fromMap(e.key, e.value));
    }
    return out;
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

  List<AppUser> _parseUsers(dynamic d) {
    final out = <AppUser>[];
    for (final e in _entries(d)) {
      out.add(AppUser.fromMap(e.key, e.value));
    }
    return out;
  }

  List<HistoryRec> _parseHistory(dynamic d) {
    final out = <HistoryRec>[];
    for (final e in _entries(d)) {
      out.add(HistoryRec.fromMap(e.key, e.value));
    }
    out.sort((a, b) => b.createdAt.compareTo(a.createdAt));
    return out;
  }

  Future<void> _pushNotif({
    required String type,
    required String title,
    required String message,
    String targetRole = 'admin',
  }) async {
    try {
      final n = AppNotif(
        id: '',
        type: type,
        title: title,
        message: message,
        targetRole: targetRole,
        createdAt: DateTime.now(),
      );
      await _call('POST', '/notifications.json', n.toMap());
    } catch (_) {
      // non-fatal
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
        _call('GET', '/users.json'),
        _call('GET', '/history.json'),
        _call('GET', '/notifications.json'),
        _call('GET', '/branches.json'),
      ]);
      final s = results[0];
      final o = results[1];
      final u = results[2];
      final h = results[3];
      final nRaw = results[4];
      final bRaw = results[5];

      stock = _parseStock(s);
      orders = _parseOrders(o);
      history = _parseHistory(h);

      if (bRaw == null) {
        final defaults = _defaultBranches();
        final data = <String, dynamic>{};
        for (final br in defaults) {
          data[br.id] = br.toMap();
        }
        await _call('PUT', '/branches.json', data);
        branches = defaults;
      } else {
        branches = _parseBranches(bRaw);
      }

      if (u == null) {
        final defaults = _defaultUsers();
        final data = <String, dynamic>{};
        for (final usr in defaults) {
          data[usr.id] = usr.toMap();
        }
        await _call('PUT', '/users.json', data);
        users = defaults;
      } else {
        users = _parseUsers(u);
      }

      final cutoff = DateTime.now().subtract(const Duration(days: 7));
      final parsedNotifs = <AppNotif>[];
      for (final e in _entries(nRaw)) {
        final item = AppNotif.fromMap(e.key, e.value);
        if (item.createdAt.isAfter(cutoff)) {
          parsedNotifs.add(item);
        }
      }
      parsedNotifs.sort((a, b) => b.createdAt.compareTo(a.createdAt));
      notifications = parsedNotifs;

      final mine = myNotifications;
      if (mine.isNotEmpty) {
        final newest = mine.first;
        if (_lastAlertId != null && _lastAlertId != newest.id) {
          activeBanner = newest;
        }
        _lastAlertId = newest.id;
      }

      if (currentUser != null) {
        final match = users.where((x) => x.id == currentUser!.id).firstOrNull;
        if (match != null) currentUser = match;
      }
    } catch (_) {
      // handled
    } finally {
      _refreshing = false;
      loading = false;
      notifyListeners();
    }
  }

  void _startTimer() {
    _timer?.cancel();
    _timer = Timer.periodic(
        const Duration(seconds: 15), (_) => refresh(silent: true));
  }

  bool loginInstant(String pin) {
    final u = users.where((x) => x.pin == pin).firstOrNull;
    if (u == null) return false;
    currentUser = u;
    _lastAlertId = null;
    notifyListeners();
    unawaited(_pushNotif(
      type: 'login',
      title: 'User Login',
      message: '${u.name} (${u.role}) logged in',
      targetRole: 'admin',
    ));
    unawaited(refresh(silent: false));
    _startTimer();
    return true;
  }

  void logout() {
    final u = currentUser;
    if (u != null) {
      unawaited(_pushNotif(
        type: 'logout',
        title: 'User Logout',
        message: '${u.name} (${u.role}) logged out',
        targetRole: 'admin',
      ));
    }
    _timer?.cancel();
    currentUser = null;
    activeBanner = null;
    notifyListeners();
  }

  Future<String?> saveBranch(Branch br, {bool isNew = false, String? oldName}) async {
    try {
      if (isNew) {
        final id = 'b_${DateTime.now().millisecondsSinceEpoch}';
        br.id = id;
        await _call('PUT', '/branches/$id.json', br.toMap());
      } else {
        await _call('PUT', '/branches/${br.id}.json', br.toMap());
        // Rename branch reference in stock items if name changed
        if (oldName != null && oldName != br.name) {
          final patch = <String, dynamic>{};
          for (final s in stock) {
            if (s.warehouse == oldName) {
              patch['${s.id}/warehouse'] = br.name;
            }
          }
          if (patch.isNotEmpty) {
            await _call('PATCH', '/stock.json', patch);
          }
        }
      }
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> deleteBranch(Branch br) async {
    try {
      await _call('DELETE', '/branches/${br.id}.json');
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> deleteAllItemsInBranch(String branchName) async {
    try {
      final patch = <String, dynamic>{};
      for (final s in stock) {
        if (s.warehouse == branchName) {
          patch[s.id] = null;
        }
      }
      if (patch.isNotEmpty) {
        await _call('PATCH', '/stock.json', patch);
      }
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> saveUser(AppUser u, {bool isNew = false}) async {
    final dup = users.any((x) => x.pin == u.pin && x.id != u.id);
    if (dup) return 'pin_taken';
    try {
      if (isNew) {
        final id = 'u_${DateTime.now().millisecondsSinceEpoch}';
        u.id = id;
        await _call('PUT', '/users/$id.json', u.toMap());
      } else {
        await _call('PUT', '/users/${u.id}.json', u.toMap());
      }
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> deleteUser(AppUser u) async {
    try {
      await _call('DELETE', '/users/${u.id}.json');
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<void> _logHistory(HistoryRec h) async {
    try {
      await _call('POST', '/history.json', h.toMap());
    } catch (_) {
      // non-fatal
    }
  }

  Future<StockItem?> _fresh(String id) async {
    final m = await _call('GET', '/stock/$id.json');
    return m is Map ? StockItem.fromMap(id, m) : null;
  }

  Future<String?> addProduct(StockItem item) async {
    try {
      final res = await _call('POST', '/stock.json', item.toMap());
      final newId = res is Map ? _str(res['name']) : '';
      if (newId.isNotEmpty && item.opening > 0) {
        await _logHistory(HistoryRec(
          id: '',
          itemId: newId,
          itemName: item.name,
          type: 'stock_in',
          qty: item.opening,
          beforeQty: 0,
          afterQty: item.opening,
          fromBranch: '',
          toBranch: item.warehouse,
          byName: currentUser?.name ?? '',
          byRole: currentUser?.role ?? '',
          note: 'Opening Stock',
          createdAt: DateTime.now(),
        ));
      }
      unawaited(_pushNotif(
        type: 'stock_in',
        title: 'New Product Added',
        message:
            '${currentUser?.name ?? ""} added ${item.name} (${item.warehouse})',
        targetRole: 'admin',
      ));
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> addStockIn(StockItem item, int qty, {String note = ''}) async {
    try {
      final fresh = await _fresh(item.id) ?? item;
      final before = fresh.remaining;
      fresh.stockIn += qty;
      await _call('PATCH', '/stock/${item.id}.json', fresh.stockPatch());
      await _logHistory(HistoryRec(
        id: '',
        itemId: fresh.id,
        itemName: fresh.name,
        type: 'stock_in',
        qty: qty,
        beforeQty: before,
        afterQty: fresh.remaining,
        fromBranch: '',
        toBranch: fresh.warehouse,
        byName: currentUser?.name ?? '',
        byRole: currentUser?.role ?? '',
        note: note,
        createdAt: DateTime.now(),
      ));
      unawaited(_pushNotif(
        type: 'stock_in',
        title: 'Stock In • ${fresh.name}',
        message: '${currentUser?.name ?? ""} added +$qty (${fresh.warehouse})',
        targetRole: 'admin',
      ));
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> addStockOut(StockItem item, int qty, {String note = ''}) async {
    try {
      final fresh = await _fresh(item.id) ?? item;
      if (fresh.remaining < qty) return 'insufficient';
      final before = fresh.remaining;
      fresh.stockOut += qty;
      await _call('PATCH', '/stock/${item.id}.json', fresh.stockPatch());
      await _logHistory(HistoryRec(
        id: '',
        itemId: fresh.id,
        itemName: fresh.name,
        type: 'stock_out',
        qty: qty,
        beforeQty: before,
        afterQty: fresh.remaining,
        fromBranch: fresh.warehouse,
        toBranch: '',
        byName: currentUser?.name ?? '',
        byRole: currentUser?.role ?? '',
        note: note,
        createdAt: DateTime.now(),
      ));
      unawaited(_pushNotif(
        type: 'stock_out',
        title: 'Stock Out • ${fresh.name}',
        message: '${currentUser?.name ?? ""} removed -$qty (${fresh.warehouse})',
        targetRole: 'admin',
      ));
      await refresh(silent: true);
      return null;
    } catch (_) {
      return 'offline_msg';
    }
  }

  Future<String?> transferStock({
    required StockItem fromItem,
    required String toBranch,
    required int qty,
    String note = '',
  }) async {
    if (fromItem.warehouse == toBranch) return 'same_branch';
    try {
      final freshFrom = await _fresh(fromItem.id) ?? fromItem;
      if (freshFrom.remaining < qty) return 'insufficient';

      final beforeFrom = freshFrom.remaining;
      freshFrom.stockOut += qty;
      await _call(
          'PATCH', '/stock/${freshFrom.id}.json', freshFrom.stockPatch());

      await _logHistory(HistoryRec(
        id: '',
        itemId: freshFrom.id,
        itemName: freshFrom.name,
        type: 'transfer_out',
        qty: qty,
        beforeQty: beforeFrom,
        afterQty: freshFrom.remaining,
        fromBranch: freshFrom.warehouse,
        toBranch: toBranch,
        byName: currentUser?.name ?? '',
        byRole: currentUser?.role ?? '',
        note: note,
        createdAt: DateTime.now(),
      ));

      final destMatch = stock
          .where((s) =>
              s.warehouse == toBranch &&
              s.name.toLowerCase() == freshFrom.name.toLowerCase())
          .firstOrNull;

      if (destMatch != null) {
        final freshDest = await _fresh(destMatch.id) ?? destMatch;
        final beforeDest = freshDest.remaining;
        freshDest.stockIn += qty;
        await _call(
            'PATCH', '/stock/${freshDest.id}.json', freshDest.stockPatch());
        await _logHistory(HistoryRec(
          id: '',
          itemId: freshDest.id,
          itemName: freshDest.name,
          type: 'transfer_in',
          qty: qty,
          beforeQty: beforeDest,
          afterQty: freshDest.remaining,
          fromBranch: freshFrom.warehouse,
          toBranch: toBranch,
          byName: currentUser?.name ?? '',
          byRole: currentUser?.role ?? '',
          note: note,
          createdAt: DateTime.now(),
        ));
      } else {
        final newItem = StockItem(
          id: '',
          name: freshFrom.name,
          partNo: freshFrom.partNo,
          barcode: freshFrom.barcode,
          brand: freshFrom.brand,
          supplier: freshFrom.supplier,
          warehouse: toBranch,
          opening: qty,
          purchase: freshFrom.purchase,
          selling: freshFrom.selling,
          location: '',
          photoB64: freshFrom.photoB64,
        );
        final res = await _call('POST', '/stock.json', newItem.toMap());
        final newId = res is Map ? _str(res['name']) : '';
        if (newId.isNotEmpty) {
          await _logHistory(HistoryRec(
            id: '',
            itemId: newId,
            itemName: newItem.name,
            type: 'transfer_in',
            qty: qty,
            beforeQty: 0,
            afterQty: qty,
            fromBranch: freshFrom.warehouse,
            toBranch: toBranch,
            byName: currentUser?.name ?? '',
            byRole: currentUser?.role ?? '',
            note: note,
            createdAt: DateTime.now(),
          ));
        }
      }

      unawaited(_pushNotif(
        type: 'transfer',
        title: 'Transfer to Branch',
        message:
            '${currentUser?.name ?? ""} moved $qty × ${freshFrom.name} (${freshFrom.warehouse} → $toBranch)',
        targetRole: 'admin',
      ));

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
      unawaited(_pushNotif(
        type: 'order',
        title: 'New Order Received • ${o.itemName}',
        message: '${o.createdByName} ordered ${o.qty} PCS for ${o.customer}',
        targetRole: 'store',
      ));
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
          final before = item.remaining;
          if (willDispatch) {
            if (item.remaining < o.qty) return 'insufficient';
            item.stockOut += o.qty;
          } else {
            final v = item.stockOut - o.qty;
            item.stockOut = v < 0 ? 0 : v;
          }
          await _call('PATCH', '/stock/${item.id}.json', item.stockPatch());
          if (willDispatch) {
            await _logHistory(HistoryRec(
              id: '',
              itemId: item.id,
              itemName: item.name,
              type: 'stock_out',
              qty: o.qty,
              beforeQty: before,
              afterQty: item.remaining,
              fromBranch: item.warehouse,
              toBranch: '',
              byName: currentUser?.name ?? '',
              byRole: currentUser?.role ?? '',
              note: 'Order Dispatch • ${o.customer}',
              createdAt: DateTime.now(),
            ));
          }
        }
      }
      await _call('PATCH', '/orders/${o.id}.json', {'status': newStatus});

      // Notify Sales & Admin with color-coded status
      final nType = newStatus == 'Approved'
          ? 'approved'
          : newStatus == 'Dispatched'
              ? 'dispatched'
              : newStatus == 'Rejected'
                  ? 'rejected'
                  : 'processing';
      final nTitle = newStatus == 'Approved'
          ? 'Approved ✓ • ${o.itemName}'
          : newStatus == 'Dispatched'
              ? 'Dispatched ✓ • ${o.itemName}'
              : 'Order $newStatus • ${o.itemName}';
      unawaited(_pushNotif(
        type: nType,
        title: nTitle,
        message: '${currentUser?.name ?? ""} marked ${o.customer} (${o.qty} PCS) as $newStatus',
        targetRole: 'all',
      ));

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
    final defaultBranch =
        branches.isNotEmpty ? branches.first.name : 'ስቶር 1 (መስጊድ)';
    var n = 0;
    for (final raw in rows) {
      final row = raw.map((e) => e.trim()).toList();
      String col(int i) => i < row.length ? row[i] : '';
      if (row.length < 5 || col(0).isEmpty) continue;
      final qtyNum = double.tryParse(col(4).replaceAll(',', ''));
      if (qtyNum == null) continue;
      var wh = col(3);
      if (wh.isEmpty) wh = defaultBranch;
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
// PDF & EXCEL GENERATORS (Cool Day Logo + Helvetica + NotoSansEthiopic Fallback)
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
                    'Period: ${formatEthDate(from, withTime: false)} -> ${formatEthDate(to, withTime: false)}  |  Generated: ${formatEthDate(DateTime.now())}',
                    style: const pw.TextStyle(
                        fontSize: 8.5, color: PdfColors.grey700)),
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
              fontSize: 8.5,
              fontWeight: pw.FontWeight.bold),
          cellStyle: const pw.TextStyle(fontSize: 7.8),
          headers: [
            '#',
            'Item',
            'Qty',
            'Customer',
            'By (Sales)',
            'Status',
            'Total (ETB)',
            'Ethiopian Date'
          ],
          data: [
            for (var i = 0; i < orders.length; i++)
              [
                '${i + 1}',
                orders[i].itemName,
                '${orders[i].qty}',
                '${orders[i].customer}\n${orders[i].phone}',
                orders[i].createdByName.isNotEmpty
                    ? orders[i].createdByName
                    : orders[i].createdBy,
                orders[i].status,
                fmtMoney(orders[i].total),
                formatEthDate(orders[i].createdAt),
              ],
          ],
        ),
      ],
    ),
  );

  final bytes = await doc.save();
  await Printing.sharePdf(
      bytes: bytes,
      filename:
          'CoolDay_Report_${DateFormat('yyyy-MM-dd').format(DateTime.now())}.pdf');
}

Future<void> exportSingleItemPdf(
    StockItem item, List<OrderRec> orderHistory, List<HistoryRec> moveHistory) async {
  final doc = pw.Document(theme: await _pdfTheme());
  final logo = await _pdfLogo();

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
                pw.Text('Generated: ${formatEthDate(DateTime.now())}',
                    style: const pw.TextStyle(
                        fontSize: 8.5, color: PdfColors.grey700)),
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
                  'P.N: ${item.partNo.isEmpty ? "-" : item.partNo}  |  Brand: ${item.brand.isEmpty ? "-" : item.brand}  |  Branch: ${item.warehouse}',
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
        pw.Text('Stock Movements / የመጋዘን እንቅስቃሴ (Stock In, Out & Transfer)',
            style: pw.TextStyle(fontSize: 11, fontWeight: pw.FontWeight.bold)),
        pw.SizedBox(height: 6),
        pw.TableHelper.fromTextArray(
          headerDecoration:
              pw.BoxDecoration(color: PdfColor.fromHex('#1565C0')),
          headerStyle: pw.TextStyle(
              color: PdfColors.white,
              fontSize: 8.5,
              fontWeight: pw.FontWeight.bold),
          cellStyle: const pw.TextStyle(fontSize: 7.8),
          headers: [
            'Ethiopian Date',
            'Type',
            'Qty (Before->After)',
            'From -> To',
            'By',
            'Note / Pad'
          ],
          data: moveHistory.isEmpty
              ? [
                  ['-', 'No movements yet', '-', '-', '-', '-']
                ]
              : [
                  for (final h in moveHistory)
                    [
                      formatEthDate(h.createdAt),
                      h.type,
                      '${h.qty} (${h.beforeQty}->${h.afterQty})',
                      '${h.fromBranch.isEmpty ? "-" : h.fromBranch} -> ${h.toBranch.isEmpty ? "-" : h.toBranch}',
                      h.byName,
                      h.note,
                    ],
                ],
        ),
        pw.SizedBox(height: 14),
        pw.Text('Orders / ትዕዛዞች',
            style: pw.TextStyle(fontSize: 11, fontWeight: pw.FontWeight.bold)),
        pw.SizedBox(height: 6),
        pw.TableHelper.fromTextArray(
          headerDecoration:
              pw.BoxDecoration(color: PdfColor.fromHex('#D32F2F')),
          headerStyle: pw.TextStyle(
              color: PdfColors.white,
              fontSize: 8.5,
              fontWeight: pw.FontWeight.bold),
          cellStyle: const pw.TextStyle(fontSize: 7.8),
          headers: [
            'Ethiopian Date',
            'Customer',
            'Qty',
            'Total ETB',
            'By (Sales)',
            'Status'
          ],
          data: orderHistory.isEmpty
              ? [
                  ['-', 'No orders yet', '-', '-', '-', '-']
                ]
              : [
                  for (final o in orderHistory)
                    [
                      formatEthDate(o.createdAt),
                      '${o.customer}\n${o.phone}',
                      '${o.qty}',
                      fmtMoney(o.total),
                      o.createdByName.isNotEmpty
                          ? o.createdByName
                          : o.createdBy,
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

Future<void> exportSingleItemExcel(
    StockItem item, List<OrderRec> orderHistory, List<HistoryRec> moveHistory) async {
  final excel = xl.Excel.createExcel();
  final sheet = excel['Item History'];
  excel.delete('Sheet1');

  sheet.appendRow([xl.TextCellValue('COOL DAY - Item Stock History')]);
  sheet.appendRow([xl.TextCellValue('Item'), xl.TextCellValue(item.name)]);
  sheet.appendRow([xl.TextCellValue('P.N'), xl.TextCellValue(item.partNo)]);
  sheet.appendRow(
      [xl.TextCellValue('Branch'), xl.TextCellValue(item.warehouse)]);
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
  sheet.appendRow([xl.TextCellValue('--- Stock Movements ---')]);
  sheet.appendRow([
    xl.TextCellValue('Ethiopian Date'),
    xl.TextCellValue('Type'),
    xl.TextCellValue('Qty'),
    xl.TextCellValue('Before'),
    xl.TextCellValue('After'),
    xl.TextCellValue('From'),
    xl.TextCellValue('To'),
    xl.TextCellValue('By'),
    xl.TextCellValue('Note'),
  ]);
  for (final h in moveHistory) {
    sheet.appendRow([
      xl.TextCellValue(formatEthDate(h.createdAt)),
      xl.TextCellValue(h.type),
      xl.IntCellValue(h.qty),
      xl.IntCellValue(h.beforeQty),
      xl.IntCellValue(h.afterQty),
      xl.TextCellValue(h.fromBranch),
      xl.TextCellValue(h.toBranch),
      xl.TextCellValue(h.byName),
      xl.TextCellValue(h.note),
    ]);
  }
  sheet.appendRow([]);
  sheet.appendRow([xl.TextCellValue('--- Orders ---')]);
  sheet.appendRow([
    xl.TextCellValue('Ethiopian Date'),
    xl.TextCellValue('Customer'),
    xl.TextCellValue('Phone'),
    xl.TextCellValue('Qty'),
    xl.TextCellValue('Total ETB'),
    xl.TextCellValue('By'),
    xl.TextCellValue('Status'),
  ]);
  for (final o in orderHistory) {
    sheet.appendRow([
      xl.TextCellValue(formatEthDate(o.createdAt)),
      xl.TextCellValue(o.customer),
      xl.TextCellValue(o.phone),
      xl.IntCellValue(o.qty),
      xl.DoubleCellValue(o.total),
      xl.TextCellValue(
          o.createdByName.isNotEmpty ? o.createdByName : o.createdBy),
      xl.TextCellValue(o.status),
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
    } else if (app.currentUser == null) {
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
// LOGO, LANGUAGE PILL & SPLASH SCREEN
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
// INSTANT 4-DIGIT PIN LOGIN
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
          if (mounted) setState(() => _pin = '');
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
                final dx = _wrong
                    ? 10 *
                        (1 - _shake.value) *
                        ((_shake.value * 12).toInt().isEven ? 1 : -1)
                    : 0.0;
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
// HOME SHELL (5 Bottom Tabs: Home | Warehouse | Shop | Orders | Profile)
// ============================================================================

class HomeScreen extends StatefulWidget {
  const HomeScreen({super.key});

  @override
  State<HomeScreen> createState() => _HomeScreenState();
}

class _HomeScreenState extends State<HomeScreen> {
  int _tab = 0;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final user = app.currentUser!;

    final pages = <Widget>[
      HomeTab(onJumpTab: (i) => setState(() => _tab = i)),
      const BranchStockTab(filterType: 'warehouse'),
      const BranchStockTab(filterType: 'shop'),
      OrdersTab(manage: user.isAdmin || user.role == 'store', canReport: user.canReport || user.isAdmin),
      const ProfileTab(),
    ];

    final idx = _tab >= pages.length ? 0 : _tab;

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
                  Text('${app.t('role_${user.role}')} • ${user.name}',
                      maxLines: 1,
                      overflow: TextOverflow.ellipsis,
                      style: TextStyle(fontSize: 11, color: muted(context))),
                ],
              ),
            ),
          ],
        ),
        actions: [
          Stack(
            alignment: Alignment.center,
            children: [
              IconButton(
                icon: const Icon(Icons.notifications_outlined, size: 22),
                onPressed: () {
                  app.markNotifsRead();
                  Navigator.of(context).push(
                    MaterialPageRoute(
                        builder: (_) => const NotificationsScreen()),
                  );
                },
              ),
              if (app.unreadNotifCount > 0)
                Positioned(
                  right: 7,
                  top: 7,
                  child: Container(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 5, vertical: 1),
                    decoration: BoxDecoration(
                      color: kRed,
                      borderRadius: BorderRadius.circular(10),
                    ),
                    child: Text(
                      '${app.unreadNotifCount > 99 ? "99+" : app.unreadNotifCount}',
                      style: const TextStyle(
                        color: Colors.white,
                        fontSize: 9.5,
                        fontWeight: FontWeight.bold,
                      ),
                    ),
                  ),
                ),
            ],
          ),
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
          const SizedBox(width: 8),
        ],
      ),
      body: Column(
        children: [
          if (app.activeBanner != null)
            Material(
              color: notifColor(app.activeBanner!.type),
              child: InkWell(
                onTap: () {
                  app.markNotifsRead();
                  Navigator.of(context).push(
                    MaterialPageRoute(
                        builder: (_) => const NotificationsScreen()),
                  );
                },
                child: Padding(
                  padding:
                      const EdgeInsets.symmetric(horizontal: 14, vertical: 9),
                  child: Row(
                    children: [
                      const Icon(Icons.notifications_active,
                          color: Colors.white, size: 20),
                      const SizedBox(width: 10),
                      Expanded(
                        child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            Text(app.activeBanner!.title,
                                style: const TextStyle(
                                    color: Colors.white,
                                    fontWeight: FontWeight.bold,
                                    fontSize: 13)),
                            Text(app.activeBanner!.message,
                                maxLines: 1,
                                overflow: TextOverflow.ellipsis,
                                style: const TextStyle(
                                    color: Colors.white70, fontSize: 12)),
                          ],
                        ),
                      ),
                      TextButton(
                        onPressed: () {
                          app.markNotifsRead();
                          Navigator.of(context).push(
                            MaterialPageRoute(
                                builder: (_) => const NotificationsScreen()),
                          );
                        },
                        child: const Text('VIEW',
                            style: TextStyle(
                                color: Colors.white,
                                fontWeight: FontWeight.bold)),
                      ),
                      IconButton(
                        icon: const Icon(Icons.close,
                            color: Colors.white, size: 18),
                        onPressed: app.dismissBanner,
                      ),
                    ],
                  ),
                ),
              ),
            ),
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
          Expanded(
            child: IndexedStack(index: idx, children: pages),
          ),
        ],
      ),
      floatingActionButton: (idx == 0 && (user.canOrder || user.isAdmin))
          ? FloatingActionButton.extended(
              heroTag: null,
              onPressed: () => Navigator.of(context).push(
                  MaterialPageRoute(builder: (_) => const NewOrderScreen())),
              icon: const Icon(Icons.add_shopping_cart),
              label: Text(app.t('tab_new_order')),
            )
          : null,
      bottomNavigationBar: NavigationBar(
        selectedIndex: idx,
        onDestinationSelected: (i) => setState(() => _tab = i),
        destinations: [
          NavigationDestination(
              icon: const Icon(Icons.home_outlined), label: app.t('tab_home')),
          NavigationDestination(
              icon: const Icon(Icons.warehouse_outlined),
              label: app.t('tab_warehouse')),
          NavigationDestination(
              icon: const Icon(Icons.storefront_outlined),
              label: app.t('tab_shop')),
          NavigationDestination(
              icon: const Icon(Icons.receipt_long_outlined),
              label: app.t('tab_orders')),
          NavigationDestination(
              icon: const Icon(Icons.person_outline),
              label: app.t('tab_profile')),
        ],
      ),
    );
  }
}

// ============================================================================
// HOME TAB (Quick Search Bar + Low Stock Reminder in Warehouse / Shop)
// ============================================================================

class HomeTab extends StatefulWidget {
  const HomeTab({super.key, required this.onJumpTab});
  final ValueChanged<int> onJumpTab;

  @override
  State<HomeTab> createState() => _HomeTabState();
}

class _HomeTabState extends State<HomeTab> {
  final _search = TextEditingController();

  @override
  void dispose() {
    _search.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final q = _search.text.trim().toLowerCase();
    final matches = q.isEmpty
        ? <StockItem>[]
        : app.visibleStock
            .where((s) =>
                s.name.toLowerCase().contains(q) ||
                s.partNo.toLowerCase().contains(q) ||
                s.brand.toLowerCase().contains(q))
            .toList();

    final lowWh = app.lowWarehouseItems.length;
    final lowSh = app.lowShopItems.length;

    return RefreshIndicator(
      onRefresh: () => app.refresh(silent: true),
      child: ListView(
        physics: const AlwaysScrollableScrollPhysics(),
        padding: const EdgeInsets.fromLTRB(12, 12, 12, 90),
        children: [
          // Top Summary Card
          Container(
            padding: const EdgeInsets.all(16),
            decoration: BoxDecoration(
              gradient: const LinearGradient(
                colors: [Color(0xFFD32F2F), Color(0xFFEF5350)],
                begin: Alignment.topLeft,
                end: Alignment.bottomRight,
              ),
              borderRadius: BorderRadius.circular(16),
            ),
            child: Row(
              mainAxisAlignment: MainAxisAlignment.spaceBetween,
              children: [
                Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Text(formatEthDate(DateTime.now(), withTime: false),
                        style: const TextStyle(
                            color: Colors.white70, fontSize: 12.5)),
                    const SizedBox(height: 6),
                    Text('${fmtMoney(app.dispatchedTotal)} ETB',
                        style: const TextStyle(
                            color: Colors.white,
                            fontSize: 22,
                            fontWeight: FontWeight.w800)),
                    const SizedBox(height: 8),
                    if (app.currentUser!.isAdmin || app.currentUser!.canReport)
                      OutlinedButton(
                        style: OutlinedButton.styleFrom(
                          foregroundColor: Colors.white,
                          side: const BorderSide(color: Colors.white54),
                          padding: const EdgeInsets.symmetric(
                              horizontal: 14, vertical: 6),
                          minimumSize: Size.zero,
                          tapTargetSize: MaterialTapTargetSize.shrinkWrap,
                        ),
                        onPressed: () => showReportDialog(context),
                        child: Text('${app.t('report')} →'),
                      ),
                  ],
                ),
                Column(
                  crossAxisAlignment: CrossAxisAlignment.end,
                  children: [
                    Text('${app.orders.length}',
                        style: const TextStyle(
                            color: Colors.white,
                            fontSize: 26,
                            fontWeight: FontWeight.bold)),
                    Text(app.t('kpi_orders'),
                        style: const TextStyle(
                            color: Colors.white70, fontSize: 11.5)),
                  ],
                ),
              ],
            ),
          ),
          const SizedBox(height: 12),

          // Quick Search Bar right at the top
          TextField(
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
          if (q.isNotEmpty) ...[
            const SizedBox(height: 8),
            if (matches.isEmpty)
              Padding(
                padding: const EdgeInsets.all(20),
                child: Center(child: Text(app.t('no_items'))),
              )
            else
              for (final s in matches.take(15)) _StockRowCard(item: s),
          ],
          const SizedBox(height: 14),

          // Low Stock Reminder (In Warehouse vs In Shop)
          Text(app.t('low_stock_reminder'),
              style:
                  const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
          const SizedBox(height: 8),
          Row(
            children: [
              Expanded(
                child: Card(
                  margin: EdgeInsets.zero,
                  child: InkWell(
                    borderRadius: BorderRadius.circular(14),
                    onTap: () => widget.onJumpTab(1),
                    child: Padding(
                      padding: const EdgeInsets.all(14),
                      child: Row(
                        mainAxisAlignment: MainAxisAlignment.spaceBetween,
                        children: [
                          Text(app.t('in_warehouse'),
                              style:
                                  const TextStyle(fontWeight: FontWeight.w600)),
                          Text('$lowWh >',
                              style: TextStyle(
                                  fontWeight: FontWeight.w800,
                                  color: lowWh > 0 ? kRed : Colors.green)),
                        ],
                      ),
                    ),
                  ),
                ),
              ),
              const SizedBox(width: 10),
              Expanded(
                child: Card(
                  margin: EdgeInsets.zero,
                  child: InkWell(
                    borderRadius: BorderRadius.circular(14),
                    onTap: () => widget.onJumpTab(2),
                    child: Padding(
                      padding: const EdgeInsets.all(14),
                      child: Row(
                        mainAxisAlignment: MainAxisAlignment.spaceBetween,
                        children: [
                          Text(app.t('in_shop'),
                              style:
                                  const TextStyle(fontWeight: FontWeight.w600)),
                          Text('$lowSh >',
                              style: TextStyle(
                                  fontWeight: FontWeight.w800,
                                  color: lowSh > 0 ? kRed : Colors.green)),
                        ],
                      ),
                    ),
                  ),
                ),
              ),
            ],
          ),
          const SizedBox(height: 14),

          // Quick Actions
          Row(
            children: [
              if (app.currentUser!.isAdmin || app.currentUser!.canAddItem)
                Expanded(
                  child: OutlinedButton.icon(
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
                    label: Text(app.t('bulk_import'),
                        overflow: TextOverflow.ellipsis),
                  ),
                ),
            ],
          ),
        ],
      ),
    );
  }
}

// ============================================================================
// BRANCH STOCK TAB (Shared by Warehouse Tab & Shop Tab)
// ============================================================================

class BranchStockTab extends StatefulWidget {
  const BranchStockTab({super.key, required this.filterType});
  final String filterType; // 'warehouse' | 'shop'

  @override
  State<BranchStockTab> createState() => _BranchStockTabState();
}

class _BranchStockTabState extends State<BranchStockTab> {
  final TextEditingController _search = TextEditingController();
  String _selectedBranch = 'all';

  @override
  void dispose() {
    _search.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final user = app.currentUser!;
    final isShop = widget.filterType == 'shop';
    final typedBranches = (isShop ? app.shopBranches : app.warehouseBranches)
        .where((b) => user.canSeeBranch(b.name))
        .toList();
    final typedNames = typedBranches.map((b) => b.name).toSet();

    if (_selectedBranch != 'all' && !typedNames.contains(_selectedBranch)) {
      _selectedBranch = 'all';
    }

    final q = _search.text.trim().toLowerCase();
    final list = app.visibleStock.where((s) {
      final matchesType = isShop
          ? app.isShopName(s.warehouse)
          : !app.isShopName(s.warehouse);
      if (!matchesType) return false;
      if (_selectedBranch != 'all' && s.warehouse != _selectedBranch) {
        return false;
      }
      if (q.isEmpty) return true;
      return s.name.toLowerCase().contains(q) ||
          s.partNo.toLowerCase().contains(q) ||
          s.brand.toLowerCase().contains(q);
    }).toList();

    return Scaffold(
      backgroundColor: Colors.transparent,
      floatingActionButton: user.canAddItem
          ? FloatingActionButton.extended(
              heroTag: null,
              onPressed: () => Navigator.of(context).push(MaterialPageRoute(
                  builder: (_) =>
                      AddProductScreen(defaultType: widget.filterType))),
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
                Padding(
                  padding:
                      const EdgeInsets.symmetric(horizontal: 3, vertical: 6),
                  child: ChoiceChip(
                    label: Text(app.t('all'),
                        style: const TextStyle(fontSize: 12)),
                    selected: _selectedBranch == 'all',
                    onSelected: (_) => setState(() => _selectedBranch = 'all'),
                  ),
                ),
                for (final b in typedBranches)
                  Padding(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 3, vertical: 6),
                    child: ChoiceChip(
                      label:
                          Text(b.name, style: const TextStyle(fontSize: 12)),
                      selected: _selectedBranch == b.name,
                      onSelected: (_) =>
                          setState(() => _selectedBranch = b.name),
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
                      itemBuilder: (_, i) => _StockRowCard(item: list[i]),
                    ),
            ),
          ),
        ],
      ),
    );
  }
}

class _StockRowCard extends StatelessWidget {
  const _StockRowCard({required this.item});
  final StockItem item;

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final user = app.currentUser!;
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
                        final res = await showDialog<Map<String, dynamic>>(
                          context: context,
                          builder: (_) => QtyNoteDialog(
                              title: '${app.t('stock_in')} • ${item.name}'),
                        );
                        if (res != null && context.mounted) {
                          final err = await app.addStockIn(item, res['qty'],
                              note: res['note']);
                          if (context.mounted) {
                            toast(context, app.t(err ?? 'saved'));
                          }
                        }
                      } else if (v == 'stock_out') {
                        final res = await showDialog<Map<String, dynamic>>(
                          context: context,
                          builder: (_) => QtyNoteDialog(
                              title: '${app.t('stock_out')} • ${item.name}'),
                        );
                        if (res != null && context.mounted) {
                          final err = await app.addStockOut(item, res['qty'],
                              note: res['note']);
                          if (context.mounted) {
                            toast(context, app.t(err ?? 'saved'));
                          }
                        }
                      } else if (v == 'transfer') {
                        await showTransferDialog(context, item);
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
                      if (user.canStockIn)
                        PopupMenuItem(
                            value: 'stock_in', child: Text(app.t('stock_in'))),
                      if (user.canStockOut)
                        PopupMenuItem(
                            value: 'stock_out',
                            child: Text(app.t('stock_out'))),
                      if (user.canTransfer)
                        PopupMenuItem(
                            value: 'transfer',
                            child: Text(app.t('transfer_branch'),
                                style: const TextStyle(
                                    color: Color(0xFF1565C0),
                                    fontWeight: FontWeight.w600))),
                      if (user.canDelete)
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
// FAST NEW ORDER SCREEN (Search after 2+ letters + Default Signature)
// ============================================================================

class NewOrderScreen extends StatefulWidget {
  const NewOrderScreen({super.key});

  @override
  State<NewOrderScreen> createState() => _NewOrderScreenState();
}

class _NewOrderScreenState extends State<NewOrderScreen> {
  final _form = GlobalKey<FormState>();
  final _searchCtrl = TextEditingController();
  final _qty = TextEditingController();
  final _price = TextEditingController();
  final _cust = TextEditingController();
  final _phone = TextEditingController();
  late final TextEditingController _sig;

  StockItem? _selected;
  String _pay = 'Cash';
  bool _busy = false;
  bool _sigInit = false;

  @override
  void didChangeDependencies() {
    super.didChangeDependencies();
    if (!_sigInit) {
      final user = AppScope.of(context).currentUser;
      _sig = TextEditingController(text: user?.name ?? '');
      _sigInit = true;
    }
  }

  @override
  void dispose() {
    _searchCtrl.dispose();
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
    final user = app.currentUser!;
    if (_selected == null) {
      toast(context, app.t('select_item'));
      return;
    }
    if (!_form.currentState!.validate()) return;
    setState(() => _busy = true);
    final order = OrderRec(
      id: '',
      itemId: _selected!.id,
      itemName: _selected!.name,
      warehouse: _selected!.warehouse,
      qty: int.parse(_qty.text.trim()),
      unitPrice: _num(_price.text),
      total: _total,
      payment: _pay,
      customer: _cust.text.trim(),
      phone: _phone.text.trim(),
      signature: _sig.text.trim().isEmpty ? user.name : _sig.text.trim(),
      status: 'Pending',
      createdAt: DateTime.now(),
      createdBy: user.role,
      createdByName: user.name,
    );
    final err = await app.submitOrder(order);
    if (!mounted) return;
    setState(() => _busy = false);
    toast(context, app.t(err ?? 'order_saved'));
    if (err == null) Navigator.pop(context);
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final q = _searchCtrl.text.trim().toLowerCase();
    final showSuggestions = q.length >= 2 && _selected == null;
    final suggestions = showSuggestions
        ? app.visibleStock
            .where((s) =>
                s.remaining > 0 &&
                (s.name.toLowerCase().contains(q) ||
                    s.partNo.toLowerCase().contains(q)))
            .take(8)
            .toList()
        : <StockItem>[];

    return Scaffold(
      appBar: AppBar(title: Text(app.t('tab_new_order'))),
      body: Form(
        key: _form,
        child: ListView(
          padding: const EdgeInsets.all(14),
          children: [
            TextField(
              controller: _searchCtrl,
              onChanged: (_) => setState(() => _selected = null),
              decoration: InputDecoration(
                labelText: app.t('select_item'),
                hintText: app.t('search_2_hint'),
                prefixIcon: const Icon(Icons.search),
                suffixIcon: _searchCtrl.text.isEmpty
                    ? null
                    : IconButton(
                        icon: const Icon(Icons.clear),
                        onPressed: () => setState(() {
                          _searchCtrl.clear();
                          _selected = null;
                        }),
                      ),
              ),
            ),
            if (showSuggestions)
              Card(
                margin: const EdgeInsets.only(top: 6),
                child: suggestions.isEmpty
                    ? Padding(
                        padding: const EdgeInsets.all(14),
                        child: Text(app.t('no_items')),
                      )
                    : Column(
                        children: [
                          for (final s in suggestions)
                            ListTile(
                              dense: true,
                              title: Text(s.name,
                                  style: const TextStyle(
                                      fontWeight: FontWeight.w600)),
                              subtitle: Text(
                                  '${s.warehouse} • ${app.t('remaining')}: ${s.remaining}'),
                              trailing: Text(
                                  s.selling > 0
                                      ? '${fmtMoney(s.selling)} ETB'
                                      : '-',
                                  style: const TextStyle(
                                      color: kRed,
                                      fontWeight: FontWeight.bold)),
                              onTap: () => setState(() {
                                _selected = s;
                                _searchCtrl.text = s.name;
                                if (s.selling > 0) {
                                  _price.text =
                                      s.selling == s.selling.roundToDouble()
                                          ? s.selling.toStringAsFixed(0)
                                          : s.selling.toString();
                                } else {
                                  _price.clear();
                                }
                              }),
                            ),
                        ],
                      ),
              ),
            if (_selected != null) ...[
              const SizedBox(height: 8),
              Container(
                padding: const EdgeInsets.all(10),
                decoration: BoxDecoration(
                  color: const Color(0xFF1565C0).withValues(alpha: 0.08),
                  borderRadius: BorderRadius.circular(10),
                ),
                child: Text(
                  '${_selected!.warehouse}  •  ${app.t('remaining')}: ${_selected!.remaining}',
                  style: const TextStyle(
                      color: Color(0xFF1565C0), fontWeight: FontWeight.w700),
                ),
              ),
            ],
            const SizedBox(height: 12),
            TextFormField(
              controller: _cust,
              decoration: InputDecoration(labelText: app.t('customer_name')),
              validator: (v) =>
                  (v == null || v.trim().isEmpty) ? app.t('required') : null,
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
                      if (_selected != null && n > _selected!.remaining) {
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
                    decoration: InputDecoration(labelText: app.t('unit_price')),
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
    );
  }
}

// ============================================================================
// PROFILE TAB (Cool Day Logo + User Management + Dynamic Branch Management)
// ============================================================================

class ProfileTab extends StatelessWidget {
  const ProfileTab({super.key});

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final user = app.currentUser!;

    return ListView(
      padding: const EdgeInsets.all(14),
      children: [
        Card(
          margin: EdgeInsets.zero,
          child: Padding(
            padding: const EdgeInsets.all(18),
            child: Column(
              children: [
                const CoolDayLogoWidget(size: 72),
                const SizedBox(height: 10),
                Text(user.name,
                    style: const TextStyle(
                        fontSize: 18, fontWeight: FontWeight.bold)),
                const SizedBox(height: 4),
                StatusBadge(app.t('role_${user.role}'),
                    user.isAdmin ? kRed : const Color(0xFF1565C0)),
              ],
            ),
          ),
        ),
        const SizedBox(height: 14),
        if (user.isAdmin) ...[
          Card(
            margin: const EdgeInsets.only(bottom: 8),
            child: ListTile(
              leading: const Icon(Icons.people_outline, color: kRed),
              title: Text(app.t('user_mgmt'),
                  style: const TextStyle(fontWeight: FontWeight.w600)),
              subtitle: Text('${app.users.length} users'),
              trailing: const Icon(Icons.chevron_right),
              onTap: () => Navigator.of(context).push(
                  MaterialPageRoute(builder: (_) => const UsersScreen())),
            ),
          ),
          Card(
            margin: const EdgeInsets.only(bottom: 8),
            child: ListTile(
              leading: const Icon(Icons.account_tree_outlined, color: kRed),
              title: Text(app.t('my_branches'),
                  style: const TextStyle(fontWeight: FontWeight.w600)),
              subtitle: Text(
                  '${app.warehouseBranches.length} Warehouse • ${app.shopBranches.length} Shop'),
              trailing: const Icon(Icons.chevron_right),
              onTap: () => Navigator.of(context).push(
                  MaterialPageRoute(builder: (_) => const BranchesScreen())),
            ),
          ),
        ],
        Card(
          margin: const EdgeInsets.only(bottom: 8),
          child: ListTile(
            leading: Icon(app.dark ? Icons.light_mode : Icons.dark_mode),
            title: Text(app.t('theme')),
            onTap: app.toggleTheme,
          ),
        ),
        Card(
          margin: const EdgeInsets.only(bottom: 8),
          child: ListTile(
            leading: const Icon(Icons.logout, color: kRed),
            title: Text(app.t('logout'),
                style:
                    const TextStyle(color: kRed, fontWeight: FontWeight.w600)),
            onTap: app.logout,
          ),
        ),
        const SizedBox(height: 20),
        Center(
          child: Text('Designed by Mohammed Ahmed',
              style: TextStyle(fontSize: 11.5, color: muted(context))),
        ),
      ],
    );
  }
}

class BranchesScreen extends StatefulWidget {
  const BranchesScreen({super.key});

  @override
  State<BranchesScreen> createState() => _BranchesScreenState();
}

class _BranchesScreenState extends State<BranchesScreen> {
  String _filter = 'all';

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final list = app.branches
        .where((b) => _filter == 'all' || b.type == _filter)
        .toList();

    return Scaffold(
      appBar: AppBar(title: Text(app.t('my_branches'))),
      floatingActionButton: FloatingActionButton.extended(
        heroTag: null,
        onPressed: () => showBranchEditor(context),
        icon: const Icon(Icons.add_business),
        label: Text(app.t('add_branch')),
      ),
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(12, 10, 12, 6),
            child: SegmentedButton<String>(
              showSelectedIcon: false,
              segments: [
                ButtonSegment(value: 'all', label: Text(app.t('all'))),
                ButtonSegment(value: 'shop', label: Text(app.t('shop'))),
                ButtonSegment(
                    value: 'warehouse', label: Text(app.t('warehouse_type'))),
              ],
              selected: {_filter},
              onSelectionChanged: (s) => setState(() => _filter = s.first),
            ),
          ),
          Expanded(
            child: ListView.builder(
              padding: const EdgeInsets.only(bottom: 90),
              itemCount: list.length,
              itemBuilder: (_, i) {
                final br = list[i];
                final count =
                    app.stock.where((s) => s.warehouse == br.name).length;
                return Card(
                  child: ListTile(
                    leading: CircleAvatar(
                      backgroundColor: br.isShop
                          ? const Color(0xFF2E7D32).withValues(alpha: 0.14)
                          : kRed.withValues(alpha: 0.14),
                      child: Icon(
                        br.isShop ? Icons.storefront : Icons.warehouse,
                        color: br.isShop ? const Color(0xFF2E7D32) : kRed,
                        size: 20,
                      ),
                    ),
                    title: Text(br.name,
                        style: const TextStyle(fontWeight: FontWeight.w700)),
                    subtitle: Text(
                        '${br.isShop ? app.t('shop') : app.t('warehouse_type')} • $count items'),
                    trailing: Row(
                      mainAxisSize: MainAxisSize.min,
                      children: [
                        IconButton(
                          tooltip: app.t('edit_branch'),
                          icon: const Icon(Icons.edit_outlined),
                          onPressed: () =>
                              showBranchEditor(context, branch: br),
                        ),
                        PopupMenuButton<String>(
                          onSelected: (v) async {
                            if (v == 'clear_items') {
                              final ok = await confirmDialog(
                                  context,
                                  '${app.t('delete_all_items')} (${br.name})?');
                              if (ok && context.mounted) {
                                final err =
                                    await app.deleteAllItemsInBranch(br.name);
                                if (context.mounted) {
                                  toast(context,
                                      app.t(err ?? 'branch_cleared'));
                                }
                              }
                            } else if (v == 'delete_branch') {
                              final ok = await confirmDialog(
                                  context, app.t('confirm_delete'));
                              if (ok && context.mounted) {
                                final err = await app.deleteBranch(br);
                                if (context.mounted) {
                                  toast(context, app.t(err ?? 'saved'));
                                }
                              }
                            }
                          },
                          itemBuilder: (_) => [
                            PopupMenuItem(
                              value: 'clear_items',
                              child: Text(app.t('delete_all_items'),
                                  style: const TextStyle(color: kRed)),
                            ),
                            PopupMenuItem(
                              value: 'delete_branch',
                              child: Text(app.t('delete'),
                                  style: const TextStyle(color: kRed)),
                            ),
                          ],
                        ),
                      ],
                    ),
                  ),
                );
              },
            ),
          ),
        ],
      ),
    );
  }
}

Future<void> showBranchEditor(BuildContext context, {Branch? branch}) async {
  final app = AppScope.of(context);
  final isNew = branch == null;
  final nameCtrl = TextEditingController(text: branch?.name ?? '');
  String type = branch?.type ?? 'warehouse';
  bool busy = false;

  await showDialog<void>(
    context: context,
    builder: (dctx) => StatefulBuilder(
      builder: (c, setS) => AlertDialog(
        title: Text(isNew ? app.t('add_branch') : app.t('edit_branch')),
        content: Column(
          mainAxisSize: MainAxisSize.min,
          children: [
            TextField(
              controller: nameCtrl,
              decoration: InputDecoration(labelText: app.t('branch_name')),
            ),
            const SizedBox(height: 12),
            DropdownButtonFormField<String>(
              value: type,
              decoration: InputDecoration(labelText: app.t('branch_type')),
              items: [
                DropdownMenuItem(
                    value: 'warehouse', child: Text(app.t('warehouse_type'))),
                DropdownMenuItem(value: 'shop', child: Text(app.t('shop'))),
              ],
              onChanged: (v) => setS(() => type = v ?? type),
            ),
          ],
        ),
        actions: [
          TextButton(
              onPressed: busy ? null : () => Navigator.pop(dctx),
              child: Text(app.t('cancel'))),
          FilledButton(
            onPressed: busy
                ? null
                : () async {
                    final nm = nameCtrl.text.trim();
                    if (nm.isEmpty) return;
                    setS(() => busy = true);
                    final oldName = branch?.name;
                    final b = Branch(id: branch?.id ?? '', name: nm, type: type);
                    final err = await app.saveBranch(b,
                        isNew: isNew, oldName: oldName);
                    if (dctx.mounted) Navigator.pop(dctx);
                    if (context.mounted) toast(context, app.t(err ?? 'saved'));
                  },
            child: Text(app.t('save')),
          ),
        ],
      ),
    ),
  );
}

class UsersScreen extends StatelessWidget {
  const UsersScreen({super.key});

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return Scaffold(
      appBar: AppBar(title: Text(app.t('user_mgmt'))),
      floatingActionButton: FloatingActionButton.extended(
        heroTag: null,
        onPressed: () => showUserEditor(context),
        icon: const Icon(Icons.person_add),
        label: Text(app.t('add_user')),
      ),
      body: ListView(
        padding: const EdgeInsets.fromLTRB(12, 12, 12, 90),
        children: [
          for (final u in app.users)
            Card(
              margin: const EdgeInsets.symmetric(vertical: 5),
              child: ListTile(
                leading: CircleAvatar(
                  backgroundColor: kRed.withValues(alpha: 0.14),
                  child: Text(
                    u.name.isNotEmpty ? u.name.characters.first : '?',
                    style: const TextStyle(
                        color: kRed, fontWeight: FontWeight.bold),
                  ),
                ),
                title: Row(
                  children: [
                    Expanded(
                        child: Text(u.name,
                            style:
                                const TextStyle(fontWeight: FontWeight.w700))),
                    StatusBadge(
                        app.t('role_${u.role}'),
                        u.isAdmin
                            ? kRed
                            : u.role == 'store'
                                ? const Color(0xFF1565C0)
                                : const Color(0xFF2E7D32)),
                  ],
                ),
                subtitle: Text(
                  'PIN: ${u.pin}\n${u.branches.isEmpty ? app.t('all_branches') : u.branches.join(' • ')}',
                  style: const TextStyle(fontSize: 12),
                ),
                trailing: IconButton(
                  icon: const Icon(Icons.edit_outlined),
                  onPressed: () => showUserEditor(context, user: u),
                ),
                onTap: () => showUserEditor(context, user: u),
              ),
            ),
        ],
      ),
    );
  }
}

Future<void> showUserEditor(BuildContext context, {AppUser? user}) async {
  final app = AppScope.of(context);
  final isNew = user == null;
  final nameCtrl = TextEditingController(text: user?.name ?? '');
  final pinCtrl = TextEditingController(text: user?.pin ?? '');
  final phoneCtrl = TextEditingController(text: user?.phone ?? '');
  String role = user?.role ?? 'sales';
  final selectedBranches = Set<String>.from(user?.branches ?? []);
  bool canOrder = user?.canOrder ?? (role == 'sales' || role == 'admin');
  bool canAddItem = user?.canAddItem ?? (role == 'store' || role == 'admin');
  bool canStockIn = user?.canStockIn ?? (role == 'store' || role == 'admin');
  bool canStockOut = user?.canStockOut ?? (role == 'store' || role == 'admin');
  bool canTransfer = user?.canTransfer ?? (role == 'store' || role == 'admin');
  bool canDelete = user?.canDelete ?? (role == 'admin');
  bool canReport = user?.canReport ?? (role == 'admin');
  String? err;
  bool busy = false;

  await showModalBottomSheet<void>(
    context: context,
    isScrollControlled: true,
    useSafeArea: true,
    builder: (ctx) => StatefulBuilder(
      builder: (c, setS) => Padding(
        padding: EdgeInsets.only(
          left: 16,
          right: 16,
          top: 16,
          bottom: MediaQuery.of(c).viewInsets.bottom + 16,
        ),
        child: SingleChildScrollView(
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Row(
                mainAxisAlignment: MainAxisAlignment.spaceBetween,
                children: [
                  Text(isNew ? app.t('add_user') : app.t('edit_user'),
                      style: const TextStyle(
                          fontSize: 18, fontWeight: FontWeight.bold)),
                  if (!isNew && user.id != app.currentUser?.id)
                    IconButton(
                      icon: const Icon(Icons.delete_outline, color: kRed),
                      onPressed: () async {
                        final ok =
                            await confirmDialog(c, app.t('confirm_delete'));
                        if (!ok) return;
                        await app.deleteUser(user);
                        if (ctx.mounted) Navigator.pop(ctx);
                      },
                    ),
                ],
              ),
              const SizedBox(height: 10),
              TextField(
                controller: nameCtrl,
                decoration: InputDecoration(labelText: app.t('full_name')),
              ),
              const SizedBox(height: 10),
              Row(
                children: [
                  Expanded(
                    child: TextField(
                      controller: pinCtrl,
                      maxLength: 4,
                      keyboardType: TextInputType.number,
                      inputFormatters: [FilteringTextInputFormatter.digitsOnly],
                      decoration: InputDecoration(
                          labelText: app.t('pin_code'), counterText: ''),
                    ),
                  ),
                  const SizedBox(width: 10),
                  Expanded(
                    child: TextField(
                      controller: phoneCtrl,
                      keyboardType: TextInputType.phone,
                      decoration: InputDecoration(labelText: app.t('phone')),
                    ),
                  ),
                ],
              ),
              const SizedBox(height: 10),
              DropdownButtonFormField<String>(
                value: role,
                decoration: InputDecoration(labelText: app.t('role')),
                items: [
                  DropdownMenuItem(
                      value: 'admin', child: Text(app.t('role_admin'))),
                  DropdownMenuItem(
                      value: 'sales', child: Text(app.t('role_sales'))),
                  DropdownMenuItem(
                      value: 'store', child: Text(app.t('role_store'))),
                ],
                onChanged: (v) {
                  if (v == null) return;
                  setS(() {
                    role = v;
                    if (v == 'admin') {
                      canOrder = canAddItem = canStockIn = canStockOut =
                          canTransfer = canDelete = canReport = true;
                    } else if (v == 'sales') {
                      canOrder = true;
                      canAddItem = canStockIn =
                          canStockOut = canTransfer = canDelete = false;
                    } else {
                      canOrder = false;
                      canAddItem =
                          canStockIn = canStockOut = canTransfer = true;
                    }
                  });
                },
              ),
              const SizedBox(height: 12),
              Text(app.t('permissions'),
                  style: const TextStyle(fontWeight: FontWeight.bold)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_order')),
                  value: canOrder,
                  onChanged: (v) => setS(() => canOrder = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_add')),
                  value: canAddItem,
                  onChanged: (v) => setS(() => canAddItem = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_stock_in')),
                  value: canStockIn,
                  onChanged: (v) => setS(() => canStockIn = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_stock_out')),
                  value: canStockOut,
                  onChanged: (v) => setS(() => canStockOut = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_transfer')),
                  value: canTransfer,
                  onChanged: (v) => setS(() => canTransfer = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_delete')),
                  value: canDelete,
                  onChanged: (v) => setS(() => canDelete = v ?? false)),
              CheckboxListTile(
                  dense: true,
                  contentPadding: EdgeInsets.zero,
                  title: Text(app.t('perm_report')),
                  value: canReport,
                  onChanged: (v) => setS(() => canReport = v ?? false)),
              const SizedBox(height: 8),
              Text(app.t('branches_access'),
                  style: const TextStyle(fontWeight: FontWeight.bold)),
              const SizedBox(height: 6),
              Wrap(
                spacing: 6,
                runSpacing: 6,
                children: [
                  for (final br in app.branches)
                    FilterChip(
                      label:
                          Text(br.name, style: const TextStyle(fontSize: 12)),
                      selected: selectedBranches.contains(br.name),
                      onSelected: (sel) => setS(() {
                        if (sel) {
                          selectedBranches.add(br.name);
                        } else {
                          selectedBranches.remove(br.name);
                        }
                      }),
                    ),
                ],
              ),
              if (err != null) ...[
                const SizedBox(height: 8),
                Text(err!, style: const TextStyle(color: kRed, fontSize: 12)),
              ],
              const SizedBox(height: 14),
              FilledButton(
                onPressed: busy
                    ? null
                    : () async {
                        final nm = nameCtrl.text.trim();
                        final pn = pinCtrl.text.trim();
                        if (nm.isEmpty) {
                          setS(() => err = app.t('required'));
                          return;
                        }
                        if (pn.length != 4) {
                          setS(() => err = app.t('pin_len'));
                          return;
                        }
                        setS(() => busy = true);
                        final edited = AppUser(
                          id: user?.id ?? '',
                          name: nm,
                          pin: pn,
                          role: role,
                          phone: phoneCtrl.text.trim(),
                          branches: selectedBranches.toList(),
                          canOrder: canOrder,
                          canAddItem: canAddItem,
                          canStockIn: canStockIn,
                          canStockOut: canStockOut,
                          canTransfer: canTransfer,
                          canDelete: canDelete,
                          canReport: canReport,
                        );
                        final res = await app.saveUser(edited, isNew: isNew);
                        if (res != null) {
                          setS(() {
                            busy = false;
                            err = app.t(res);
                          });
                          return;
                        }
                        if (ctx.mounted) Navigator.pop(ctx);
                        if (context.mounted) toast(context, app.t('saved'));
                      },
                child: Text(app.t('save')),
              ),
            ],
          ),
        ),
      ),
    ),
  );
}

// ============================================================================
// NOTIFICATIONS SCREEN (Kept for 7 days • Color-Coded Status)
// ============================================================================

class NotificationsScreen extends StatelessWidget {
  const NotificationsScreen({super.key});

  IconData _iconFor(String type) {
    switch (type) {
      case 'login':
        return Icons.login;
      case 'logout':
        return Icons.logout;
      case 'order':
        return Icons.shopping_cart_outlined;
      case 'approved':
      case 'dispatched':
        return Icons.check_circle_outline;
      case 'rejected':
        return Icons.cancel_outlined;
      case 'transfer':
        return Icons.swap_horiz;
      case 'stock_in':
        return Icons.download;
      case 'stock_out':
        return Icons.upload;
      default:
        return Icons.notifications_none;
    }
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    final now = DateTime.now();
    final todayStart = DateTime(now.year, now.month, now.day);
    final list = app.myNotifications;
    final todayList =
        list.where((n) => !n.createdAt.isBefore(todayStart)).toList();
    final earlierList =
        list.where((n) => n.createdAt.isBefore(todayStart)).toList();

    return Scaffold(
      appBar: AppBar(
        centerTitle: true,
        title: Text('Kept for 7 days',
            style: TextStyle(fontSize: 13.5, color: muted(context))),
      ),
      body: RefreshIndicator(
        onRefresh: () => app.refresh(silent: true),
        child: list.isEmpty
            ? ListView(
                physics: const AlwaysScrollableScrollPhysics(),
                children: [
                  const SizedBox(height: 120),
                  Center(
                    child: Text('No notifications',
                        style: TextStyle(color: muted(context))),
                  ),
                ],
              )
            : ListView(
                physics: const AlwaysScrollableScrollPhysics(),
                padding: const EdgeInsets.fromLTRB(12, 10, 12, 24),
                children: [
                  if (todayList.isNotEmpty) ...[
                    Padding(
                      padding: const EdgeInsets.fromLTRB(4, 4, 4, 8),
                      child: Text('Today',
                          style: TextStyle(
                              fontSize: 14,
                              fontWeight: FontWeight.w600,
                              color: muted(context))),
                    ),
                    for (final n in todayList) _notifCard(context, n),
                  ],
                  if (earlierList.isNotEmpty) ...[
                    Padding(
                      padding: const EdgeInsets.fromLTRB(4, 16, 4, 8),
                      child: Text('Earlier',
                          style: TextStyle(
                              fontSize: 14,
                              fontWeight: FontWeight.w600,
                              color: muted(context))),
                    ),
                    for (final n in earlierList) _notifCard(context, n),
                  ],
                ],
              ),
      ),
    );
  }

  Widget _notifCard(BuildContext context, AppNotif n) {
    final color = notifColor(n.type);
    return Card(
      margin: const EdgeInsets.only(bottom: 10),
      child: Padding(
        padding: const EdgeInsets.all(14),
        child: Row(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Container(
              width: 42,
              height: 42,
              decoration: BoxDecoration(
                color: color.withValues(alpha: 0.12),
                borderRadius: BorderRadius.circular(10),
              ),
              child: Icon(_iconFor(n.type), color: color, size: 21),
            ),
            const SizedBox(width: 12),
            Expanded(
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Row(
                    children: [
                      Expanded(
                        child: Text(n.title,
                            style: TextStyle(
                                fontSize: 14.5,
                                fontWeight: FontWeight.w700,
                                color: color)),
                      ),
                      const SizedBox(width: 8),
                      Text(_timeAgo(n.createdAt),
                          style:
                              TextStyle(fontSize: 12, color: muted(context))),
                    ],
                  ),
                  const SizedBox(height: 4),
                  Text(n.message,
                      style: TextStyle(fontSize: 13, color: muted(context))),
                ],
              ),
            ),
          ],
        ),
      ),
    );
  }
}

// ============================================================================
// SHARED WIDGETS & DIALOGS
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

class QtyNoteDialog extends StatefulWidget {
  const QtyNoteDialog({super.key, required this.title});
  final String title;

  @override
  State<QtyNoteDialog> createState() => _QtyNoteDialogState();
}

class _QtyNoteDialogState extends State<QtyNoteDialog> {
  final _qty = TextEditingController();
  final _note = TextEditingController();
  String? _err;

  @override
  void dispose() {
    _qty.dispose();
    _note.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    final app = AppScope.of(context);
    return AlertDialog(
      title: Text(widget.title),
      content: Column(
        mainAxisSize: MainAxisSize.min,
        children: [
          TextField(
            controller: _qty,
            autofocus: true,
            keyboardType: TextInputType.number,
            inputFormatters: [FilteringTextInputFormatter.digitsOnly],
            decoration: InputDecoration(labelText: app.t('qty'), errorText: _err),
          ),
          const SizedBox(height: 10),
          TextField(
            controller: _note,
            decoration: InputDecoration(labelText: app.t('pad_note')),
          ),
        ],
      ),
      actions: [
        TextButton(
            onPressed: () => Navigator.pop(context),
            child: Text(app.t('cancel'))),
        FilledButton(
          onPressed: () {
            final q = int.tryParse(_qty.text.trim());
            if (q == null || q <= 0) {
              setState(() => _err = app.t('invalid_number'));
              return;
            }
            Navigator.pop(context, {'qty': q, 'note': _note.text.trim()});
          },
          child: Text(app.t('save')),
        ),
      ],
    );
  }
}

Future<void> showTransferDialog(BuildContext context, StockItem item) async {
  final app = AppScope.of(context);
  final destOptions =
      app.branches.where((b) => b.name != item.warehouse).toList();
  if (destOptions.isEmpty) return;
  String dest = destOptions.first.name;
  final qtyCtrl = TextEditingController();
  final noteCtrl = TextEditingController();
  String? err;
  bool busy = false;

  await showDialog<void>(
    context: context,
    builder: (dctx) => StatefulBuilder(
      builder: (c, setS) => AlertDialog(
        title: Text(app.t('transfer_branch')),
        content: SingleChildScrollView(
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Text(item.name,
                  style: const TextStyle(
                      fontWeight: FontWeight.bold, fontSize: 15)),
              Text(
                  '${app.t('from_branch')}: ${item.warehouse} (${item.remaining})',
                  style: TextStyle(fontSize: 12, color: muted(c))),
              const SizedBox(height: 12),
              DropdownButtonFormField<String>(
                value: dest,
                isExpanded: true,
                decoration: InputDecoration(labelText: app.t('to_branch')),
                items: [
                  for (final b in destOptions)
                    DropdownMenuItem(
                      value: b.name,
                      child: Text(
                        '${b.name} (${b.isShop ? app.t('shop') : app.t('warehouse_type')})',
                        overflow: TextOverflow.ellipsis,
                      ),
                    ),
                ],
                onChanged: (v) => setS(() => dest = v ?? dest),
              ),
              const SizedBox(height: 10),
              TextField(
                controller: qtyCtrl,
                keyboardType: TextInputType.number,
                inputFormatters: [FilteringTextInputFormatter.digitsOnly],
                decoration:
                    InputDecoration(labelText: app.t('qty'), errorText: err),
              ),
              const SizedBox(height: 10),
              TextField(
                controller: noteCtrl,
                decoration: InputDecoration(labelText: app.t('pad_note')),
              ),
            ],
          ),
        ),
        actions: [
          TextButton(
              onPressed: busy ? null : () => Navigator.pop(dctx),
              child: Text(app.t('cancel'))),
          FilledButton(
            onPressed: busy
                ? null
                : () async {
                    final q = int.tryParse(qtyCtrl.text.trim());
                    if (q == null || q <= 0) {
                      setS(() => err = app.t('invalid_number'));
                      return;
                    }
                    if (q > item.remaining) {
                      setS(() => err = app.t('qty_exceeds'));
                      return;
                    }
                    setS(() => busy = true);
                    final res = await app.transferStock(
                      fromItem: item,
                      toBranch: dest,
                      qty: q,
                      note: noteCtrl.text.trim(),
                    );
                    if (dctx.mounted) Navigator.pop(dctx);
                    if (context.mounted) {
                      toast(context, app.t(res ?? 'transfer_done'));
                    }
                  },
            child: busy
                ? const SizedBox(
                    width: 16,
                    height: 16,
                    child: CircularProgressIndicator(
                        strokeWidth: 2, color: Colors.white))
                : Text(app.t('save')),
          ),
        ],
      ),
    ),
  );
}

// ============================================================================
// ADD PRODUCT SCREEN
// ============================================================================

class AddProductScreen extends StatefulWidget {
  const AddProductScreen({super.key, this.defaultType = 'warehouse'});
  final String defaultType;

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

  String? _wh;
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
    if (_wh == null) return;
    setState(() => _saving = true);
    final item = StockItem(
      id: '',
      name: _name.text.trim(),
      partNo: _part.text.trim(),
      barcode: _barcode.text.trim(),
      brand: _brand.text.trim(),
      supplier: _supplier.text.trim(),
      warehouse: _wh!,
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
    final branchList = app.branches;
    if (_wh == null && branchList.isNotEmpty) {
      final preferred = branchList
          .where((b) => b.type == widget.defaultType)
          .firstOrNull;
      _wh = preferred?.name ?? branchList.first.name;
    }

    return Scaffold(
      appBar: AppBar(title: Text(app.t('add_product'))),
      body: Form(
        key: _form,
        child: ListView(
          padding: const EdgeInsets.all(14),
          children: [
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
                    decoration: InputDecoration(labelText: app.t('branch')),
                    items: [
                      for (final b in branchList)
                        DropdownMenuItem(
                            value: b.name,
                            child: Text(b.name,
                                overflow: TextOverflow.ellipsis)),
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
// ITEM HISTORY SHEET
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
    final orderHistory = app.orders.where((o) => o.itemId == item.id).toList();
    final moveHistory = app.history.where((h) => h.itemId == item.id).toList();

    return DraggableScrollableSheet(
      initialChildSize: 0.8,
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
                            await exportSingleItemPdf(
                                item, orderHistory, moveHistory);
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
                            await exportSingleItemExcel(
                                item, orderHistory, moveHistory);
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
            Text(
                '${app.t('item_history')} (${moveHistory.length + orderHistory.length})',
                style:
                    const TextStyle(fontWeight: FontWeight.bold, fontSize: 15)),
            const SizedBox(height: 8),
            if (moveHistory.isEmpty && orderHistory.isEmpty)
              Padding(
                padding: const EdgeInsets.all(24),
                child: Center(child: Text(app.t('no_history'))),
              ),
            for (final h in moveHistory) _historyCard(h),
            for (final o in orderHistory)
              Card(
                margin: const EdgeInsets.symmetric(vertical: 4),
                child: ListTile(
                  leading: const Icon(Icons.shopping_cart_outlined, color: kRed),
                  title: Text('${o.customer} (${o.qty} PCS)',
                      style: const TextStyle(fontWeight: FontWeight.w600)),
                  subtitle: Text(
                      '${formatEthDate(o.createdAt)} • ${app.t('created_by')} ${o.createdByName.isNotEmpty ? o.createdByName : o.createdBy}\n${fmtMoney(o.unitPrice)} × ${o.qty} = ${fmtMoney(o.total)} ETB'),
                  trailing: StatusBadge(app.t(o.status), orderColor(o.status)),
                ),
              ),
          ],
        ),
      ),
    );
  }

  Widget _historyCard(HistoryRec h) {
    final isTransfer = h.type == 'transfer_out' || h.type == 'transfer_in';
    final isOut = h.type == 'stock_out' || h.type == 'transfer_out';
    final color = isTransfer
        ? const Color(0xFF1565C0)
        : (isOut ? const Color(0xFFC62828) : const Color(0xFF2E7D32));
    final title = h.type == 'transfer_out'
        ? 'Transfer Out'
        : h.type == 'transfer_in'
            ? 'Transfer In'
            : h.type == 'stock_out'
                ? 'Stock Out'
                : 'Stock In';

    return Card(
      margin: const EdgeInsets.symmetric(vertical: 4),
      child: ListTile(
        leading: Icon(
            isTransfer
                ? Icons.swap_horiz
                : (isOut ? Icons.upload : Icons.download),
            color: color),
        title: Text(
          '$title  •  ${isOut ? "-" : "+"}${h.qty} (${h.beforeQty} → ${h.afterQty})',
          style: TextStyle(
              fontWeight: FontWeight.w700, color: color, fontSize: 13.5),
        ),
        subtitle: Text(
          '${formatEthDate(h.createdAt)} • ${h.byName}\n'
          '${h.fromBranch.isNotEmpty ? "From ${h.fromBranch}" : ""}'
          '${h.fromBranch.isNotEmpty && h.toBranch.isNotEmpty ? " → " : ""}'
          '${h.toBranch.isNotEmpty ? "To ${h.toBranch}" : ""}'
          '${h.note.isNotEmpty ? "\n${h.note}" : ""}',
          style: const TextStyle(fontSize: 12),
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
// ORDERS TAB (With Inline Approve / Dispatch / Reject buttons)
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
    final who = o.createdByName.isNotEmpty
        ? o.createdByName
        : app.t('role_${o.createdBy}');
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
            Text('${formatEthDate(o.createdAt)} • ${app.t('created_by')} $who',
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
                      final busy = _busyId == o.id;
                      final canAct = widget.manage &&
                          (o.status == 'Pending' || o.status == 'Approved');
                      return OrderCard(
                        order: o,
                        footer: canAct
                            ? (busy
                                ? const SizedBox(
                                    width: 22,
                                    height: 22,
                                    child: CircularProgressIndicator(
                                        strokeWidth: 2))
                                : Wrap(
                                    spacing: 8,
                                    children: [
                                      if (o.status == 'Pending')
                                        FilledButton.icon(
                                          onPressed: () =>
                                              _act(o, 'Approved'),
                                          icon:
                                              const Icon(Icons.check, size: 18),
                                          label: Text(app.t('approve')),
                                        ),
                                      if (o.status == 'Approved')
                                        FilledButton.icon(
                                          onPressed: () =>
                                              _act(o, 'Dispatched'),
                                          icon: const Icon(
                                              Icons.local_shipping,
                                              size: 18),
                                          label:
                                              Text(app.t('mark_dispatched')),
                                        ),
                                      OutlinedButton.icon(
                                        onPressed: () => _act(o, 'Rejected'),
                                        style: OutlinedButton.styleFrom(
                                            foregroundColor: kRed),
                                        icon: const Icon(Icons.close, size: 18),
                                        label: Text(app.t('reject')),
                                      ),
                                    ],
                                  ))
                            : null,
                        menu: app.currentUser!.isAdmin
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

// ============================================================================
// BULK IMPORT DIALOG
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
        count =
            await app.bulkImportCsv(utf8.decode(bytes, allowMalformed: true));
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
                        'r410 13.6kg SWK, R410A, SWK, ስቶር 1 (መስጊድ), 20, 0, 0, A1'),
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
// DATE-FILTERED REPORT
// ============================================================================

String buildReportSummary(
    AppState app, List<OrderRec> list, DateTime from, DateTime to) {
  final dispatched = list.where((o) => o.status == 'Dispatched').toList();
  final total = dispatched.fold<double>(0, (s, o) => s + o.total);
  final b = StringBuffer()
    ..writeln('COOL DAY - ${app.t('report')}')
    ..writeln(
        '${app.t('period')}: ${formatEthDate(from, withTime: false)} -> ${formatEthDate(to, withTime: false)}')
    ..writeln('${app.t('orders_count')}: ${list.length}')
    ..writeln('${app.t('Dispatched')}: ${dispatched.length}')
    ..writeln('${app.t('total_dispatched')}: ${fmtMoney(total)} ETB')
    ..writeln('----------------------------');
  for (var i = 0; i < list.length; i++) {
    final o = list[i];
    final who = o.createdByName.isNotEmpty ? o.createdByName : o.createdBy;
    b.writeln(
        '${i + 1}. ${o.itemName} x${o.qty} | ${o.customer} | By: $who | ${fmtMoney(o.total)} ETB | ${o.status} | ${formatEthDate(o.createdAt)}');
  }
  return b.toString();
}

Future<void> showReportDialog(BuildContext context) async {
  final app = AppScope.of(context);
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
              subtitle: Text(formatEthDate(from, withTime: false)),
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
              subtitle: Text(formatEthDate(to, withTime: false)),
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
                  Text(
                      '${formatEthDate(widget.from, withTime: false)}  →  ${formatEthDate(widget.to, withTime: false)}',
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
                        Text(
                            '${app.t('orders_count')}: ${widget.orders.length}'),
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
