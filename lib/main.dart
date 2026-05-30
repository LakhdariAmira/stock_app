// ============================================================
// main.dart — StockMaster Pro  ✨ Full Animated Edition
// ============================================================
import 'dart:math' as math;
import 'dart:io';
import 'package:flutter/material.dart';
import 'package:sqflite_common_ffi/sqflite_ffi.dart';
import 'package:excel/excel.dart' hide Border;
import 'package:path_provider/path_provider.dart';

// ══════════════════════════════════════════════════════════════════════════════
// Theme Colors
// ══════════════════════════════════════════════════════════════════════════════
class AppColors {
  // Light mode
  static const lightBg1 = Color(0xFF1E3A5F);
  static const lightBg2 = Color(0xFF16213E);
  static const lightAccent = Color(0xFF4FC3F7);
  static const lightCard = Color(0xFFFFFFFF);
  static const lightSurface = Color(0xFFF0F4FF);
  static const lightText = Color(0xFF1A237E);

  // Dark mode
  static const darkBg1 = Color(0xFF0A0E1A);
  static const darkBg2 = Color(0xFF0D1B2A);
  static const darkAccent = Color(0xFF00E5FF);
  static const darkCard = Color(0xFF111827);
  static const darkSurface = Color(0xFF1C2333);
  static const darkText = Color(0xFFE0F7FA);
}

// ══════════════════════════════════════════════════════════════════════════════
// Translations
// ══════════════════════════════════════════════════════════════════════════════
class AppStrings {
  static String lang = "ar";
  static String t(String key) => _strings[lang]?[key] ?? _strings["ar"]![key]!;

  static const Map<String, Map<String, String>> _strings = {
    "ar": {
      "appName": "StockMaster Pro",
      "tagline": "إدارة مخزونك بذكاء",
      "login": "تسجيل الدخول",
      "username": "اسم المستخدم",
      "password": "كلمة المرور",
      "enter": "دخول",
      "wrongLogin": "بيانات الدخول غير صحيحة",
      "home": "الرئيسية",
      "warehouse": "المخزن",
      "reports": "التقارير",
      "settings": "الإعدادات",
      "totalValue": "إجمالي القيمة",
      "lowStockAlert": "مخزون منخفض",
      "categories": "الأصناف",
      "totalPieces": "إجمالي القطع",
      "products": "منتجات",
      "models": "موديل",
      "pieces": "قطعة",
      "manageWarehouse": "إدارة المخزن",
      "addProduct": "إضافة منتج جديد",
      "productName": "اسم المنتج",
      "productCode": "الكود (ID)",
      "imageLink": "رابط الصورة",
      "quantity": "الكمية",
      "buyPrice": "سعر الشراء",
      "sellPrice": "سعر البيع",
      "cancel": "إلغاء",
      "add": "إضافة",
      "edit": "تعديل",
      "delete": "حذف",
      "name": "الاسم",
      "stock": "المخزون",
      "save": "حفظ",
      "reportsTitle": "التقارير والإحصائيات",
      "quickSummary": "ملخص سريع",
      "inventoryBuy": "قيمة المخزون (شراء)",
      "inventorySell": "قيمة المخزون (بيع)",
      "expectedProfit": "الأرباح المتوقعة",
      "losses": "الخسائر المحتملة",
      "totalPiecesLabel": "إجمالي القطع",
      "perProduct": "قيمة كل منتج",
      "lowStockWarnings": "تحذيرات المخزون المنخفض",
      "lastOps": "آخر العمليات",
      "noOps": "لا توجد عمليات مسجلة بعد",
      "downloadReport": "تنزيل التقرير الكامل",
      "downloadReportSub": "تصدير كل الإحصائيات بصيغة Excel",
      "reportDownloaded": "✅ تم تنزيل التقرير بنجاح",
      "profitMargin": "هامش الربح",
      "costValue": "قيمة التكلفة",
      "revenueValue": "قيمة الإيرادات",
      "lossRisk": "نسبة مخاطر الخسارة",
      "settingsTitle": "الإعدادات",
      "appearance": "المظهر",
      "darkMode": "الوضع الليلي",
      "darkModeSub": "تغيير مظهر التطبيق",
      "account": "الحساب",
      "editAccount": "إدارة الحساب",
      "changePassword": "تغيير كلمة المرور",
      "updateLogin": "تحديث بيانات الدخول",
      "logout": "تسجيل الخروج",
      "logoutConfirm": "هل أنت متأكد من تسجيل الخروج؟",
      "warehouseSection": "المخزون",
      "currentProducts": "عدد المنتجات الحالية",
      "lowStockProducts": "منتجات المخزون المنخفض",
      "clearAll": "مسح جميع المنتجات",
      "clearAllSub": "حذف كل المخزون نهائياً",
      "warning": "تحذير",
      "clearAllConfirm":
          "هل أنت متأكد من حذف جميع المنتجات؟ هذا الإجراء لا يمكن التراجع عنه.",
      "deleteAll": "حذف الكل",
      "logsSection": "سجل النظام",
      "logsCount": "عدد العمليات المسجلة",
      "clearLogs": "مسح السجلات",
      "clearLogsConfirm": "هل تريد مسح جميع سجلات النظام؟",
      "clear": "مسح",
      "about": "عن التطبيق",
      "version": "الإصدار",
      "builtWith": "بُني بـ",
      "notifications": "الإشعارات",
      "enableNotifications": "تفعيل الإشعارات",
      "enableNotificationsSub": "إشعارات المخزون المنخفض والعمليات",
      "language": "اللغة",
      "chooseLanguage": "اختر اللغة",
      "arabic": "العربية",
      "french": "الفرنسية",
      "english": "الإنجليزية",
      "notifAlerts": "مركز التنبيهات",
      "noNotif": "لا توجد إشعارات",
      "lowStockItem": "تنبيه: منخفض جداً",
      "sellBuy": "بيع / شراء",
      "sell": "بيع",
      "buy": "شراء",
      "execute": "تنفيذ",
      "stockLow": "المخزون ناقص!",
      "confirmDelete": "تأكيد الحذف",
      "confirmDeleteMsg": "حذف نهائياً؟",
      "productCode2": "كود المنتج:",
      "availableQty": "الكمية المتوفرة:",
      "buyPriceLabel": "سعر الشراء:",
      "sellPriceLabel": "سعر البيع:",
      "close": "إغلاق",
      "profileUpdated": "تم تحديث بيانات الحساب بنجاح",
      "loggedIn": "تم تسجيل الدخول للنظام",
      "addedProduct": "إضافة منتج:",
      "editedProduct": "تعديل منتج",
      "deletedProduct": "حذف منتج:",
      "soldQty": "بيع",
      "boughtQty": "شراء",
      "from": "من",
      "allCleared": "تم مسح جميع المنتجات",
      "search": "ابحث عن منتج...",
      "severeLack": "نقص حاد",
      "hello": "مرحباً",
      "manageAll": "إدارة مخزونك بسهولة",
      "viewProfile": "عرض الملف الشخصي",
    },
    "fr": {
      "appName": "StockMaster Pro",
      "tagline": "Gérez votre stock intelligemment",
      "login": "Connexion",
      "username": "Nom d'utilisateur",
      "password": "Mot de passe",
      "enter": "Connexion",
      "wrongLogin": "Identifiants incorrects",
      "home": "Accueil",
      "warehouse": "Entrepôt",
      "reports": "Rapports",
      "settings": "Paramètres",
      "totalValue": "Valeur totale",
      "lowStockAlert": "Stock faible",
      "categories": "Catégories",
      "totalPieces": "Total unités",
      "products": "produits",
      "models": "modèles",
      "pieces": "pièces",
      "manageWarehouse": "Gestion entrepôt",
      "addProduct": "Ajouter un produit",
      "productName": "Nom du produit",
      "productCode": "Code (ID)",
      "imageLink": "Lien image",
      "quantity": "Quantité",
      "buyPrice": "Prix achat",
      "sellPrice": "Prix vente",
      "cancel": "Annuler",
      "add": "Ajouter",
      "edit": "Modifier",
      "delete": "Supprimer",
      "name": "Nom",
      "stock": "Stock",
      "save": "Enregistrer",
      "reportsTitle": "Rapports & Statistiques",
      "quickSummary": "Résumé rapide",
      "inventoryBuy": "Valeur stock (achat)",
      "inventorySell": "Valeur stock (vente)",
      "expectedProfit": "Bénéfices attendus",
      "losses": "Pertes potentielles",
      "totalPiecesLabel": "Total unités",
      "perProduct": "Valeur par produit",
      "lowStockWarnings": "Alertes stock faible",
      "lastOps": "Dernières opérations",
      "noOps": "Aucune opération",
      "downloadReport": "Télécharger le rapport",
      "downloadReportSub": "Exporter toutes les stats en Excel",
      "reportDownloaded": "✅ Rapport téléchargé",
      "profitMargin": "Marge bénéficiaire",
      "costValue": "Valeur coût",
      "revenueValue": "Valeur revenus",
      "lossRisk": "Risque perte",
      "settingsTitle": "Paramètres",
      "appearance": "Apparence",
      "darkMode": "Mode sombre",
      "darkModeSub": "Changer l'apparence",
      "account": "Compte",
      "editAccount": "Gérer le compte",
      "changePassword": "Changer mot de passe",
      "updateLogin": "Mettre à jour identifiants",
      "logout": "Déconnexion",
      "logoutConfirm": "Voulez-vous vous déconnecter ?",
      "warehouseSection": "Inventaire",
      "currentProducts": "Produits actuels",
      "lowStockProducts": "Produits stock faible",
      "clearAll": "Supprimer tout",
      "clearAllSub": "Supprimer tout l'inventaire",
      "warning": "Avertissement",
      "clearAllConfirm": "Supprimer tous les produits ? Action irréversible.",
      "deleteAll": "Tout supprimer",
      "logsSection": "Journal système",
      "logsCount": "Opérations enregistrées",
      "clearLogs": "Effacer journaux",
      "clearLogsConfirm": "Effacer tous les journaux ?",
      "clear": "Effacer",
      "about": "À propos",
      "version": "Version",
      "builtWith": "Construit avec",
      "notifications": "Notifications",
      "enableNotifications": "Activer notifications",
      "enableNotificationsSub": "Alertes stock et opérations",
      "language": "Langue",
      "chooseLanguage": "Choisir la langue",
      "arabic": "Arabe",
      "french": "Français",
      "english": "Anglais",
      "notifAlerts": "Centre de notifications",
      "noNotif": "Aucune notification",
      "lowStockItem": "Alerte: stock très faible",
      "sellBuy": "Vente / Achat",
      "sell": "Vendre",
      "buy": "Acheter",
      "execute": "Exécuter",
      "stockLow": "Stock insuffisant !",
      "confirmDelete": "Confirmer suppression",
      "confirmDeleteMsg": "Supprimer définitivement ?",
      "productCode2": "Code produit:",
      "availableQty": "Quantité disponible:",
      "buyPriceLabel": "Prix achat:",
      "sellPriceLabel": "Prix vente:",
      "close": "Fermer",
      "profileUpdated": "Compte mis à jour",
      "loggedIn": "Connexion réussie",
      "addedProduct": "Produit ajouté:",
      "editedProduct": "Produit modifié",
      "deletedProduct": "Produit supprimé:",
      "soldQty": "Vendu",
      "boughtQty": "Acheté",
      "from": "de",
      "allCleared": "Tous les produits supprimés",
      "search": "Rechercher...",
      "severeLack": "Pénurie grave",
      "hello": "Bonjour",
      "manageAll": "Gérez votre stock facilement",
      "viewProfile": "Voir le profil",
    },
    "en": {
      "appName": "StockMaster Pro",
      "tagline": "Manage your stock smartly",
      "login": "Login",
      "username": "Username",
      "password": "Password",
      "enter": "Sign In",
      "wrongLogin": "Incorrect credentials",
      "home": "Home",
      "warehouse": "Warehouse",
      "reports": "Reports",
      "settings": "Settings",
      "totalValue": "Total Value",
      "lowStockAlert": "Low Stock",
      "categories": "Categories",
      "totalPieces": "Total Units",
      "products": "products",
      "models": "models",
      "pieces": "units",
      "manageWarehouse": "Manage Warehouse",
      "addProduct": "Add New Product",
      "productName": "Product Name",
      "productCode": "Code (ID)",
      "imageLink": "Image URL",
      "quantity": "Quantity",
      "buyPrice": "Buy Price",
      "sellPrice": "Sell Price",
      "cancel": "Cancel",
      "add": "Add",
      "edit": "Edit",
      "delete": "Delete",
      "name": "Name",
      "stock": "Stock",
      "save": "Save",
      "reportsTitle": "Reports & Statistics",
      "quickSummary": "Quick Summary",
      "inventoryBuy": "Inventory Value (Buy)",
      "inventorySell": "Inventory Value (Sell)",
      "expectedProfit": "Expected Profits",
      "losses": "Potential Losses",
      "totalPiecesLabel": "Total Units",
      "perProduct": "Value Per Product",
      "lowStockWarnings": "Low Stock Warnings",
      "lastOps": "Recent Operations",
      "noOps": "No operations yet",
      "downloadReport": "Download Full Report",
      "downloadReportSub": "Export all stats as Excel file",
      "reportDownloaded": "✅ Report downloaded successfully",
      "profitMargin": "Profit Margin",
      "costValue": "Cost Value",
      "revenueValue": "Revenue Value",
      "lossRisk": "Loss Risk",
      "settingsTitle": "Settings",
      "appearance": "Appearance",
      "darkMode": "Dark Mode",
      "darkModeSub": "Change app appearance",
      "account": "Account",
      "editAccount": "Manage Account",
      "changePassword": "Change Password",
      "updateLogin": "Update Credentials",
      "logout": "Logout",
      "logoutConfirm": "Are you sure you want to logout?",
      "warehouseSection": "Inventory",
      "currentProducts": "Current Products",
      "lowStockProducts": "Low Stock Products",
      "clearAll": "Clear All Products",
      "clearAllSub": "Permanently delete all inventory",
      "warning": "Warning",
      "clearAllConfirm": "Delete all products? This cannot be undone.",
      "deleteAll": "Delete All",
      "logsSection": "System Log",
      "logsCount": "Recorded Operations",
      "clearLogs": "Clear Logs",
      "clearLogsConfirm": "Clear all system logs?",
      "clear": "Clear",
      "about": "About",
      "version": "Version",
      "builtWith": "Built with",
      "notifications": "Notifications",
      "enableNotifications": "Enable Notifications",
      "enableNotificationsSub": "Low stock & operation alerts",
      "language": "Language",
      "chooseLanguage": "Choose Language",
      "arabic": "Arabic",
      "french": "French",
      "english": "English",
      "notifAlerts": "Notification Center",
      "noNotif": "No notifications",
      "lowStockItem": "Alert: very low stock",
      "sellBuy": "Sell / Buy",
      "sell": "Sell",
      "buy": "Buy",
      "execute": "Execute",
      "stockLow": "Insufficient stock!",
      "confirmDelete": "Confirm Delete",
      "confirmDeleteMsg": "Delete permanently?",
      "productCode2": "Product Code:",
      "availableQty": "Available Qty:",
      "buyPriceLabel": "Buy Price:",
      "sellPriceLabel": "Sell Price:",
      "close": "Close",
      "profileUpdated": "Account updated successfully",
      "loggedIn": "Logged into system",
      "addedProduct": "Product added:",
      "editedProduct": "Product edited",
      "deletedProduct": "Product deleted:",
      "soldQty": "Sold",
      "boughtQty": "Bought",
      "from": "from",
      "allCleared": "All products cleared",
      "search": "Search products...",
      "severeLack": "Critical shortage",
      "hello": "Hello",
      "manageAll": "Manage your stock easily",
      "viewProfile": "View Profile",
    },
  };
}

// ══════════════════════════════════════════════════════════════════════════════
// main
// ══════════════════════════════════════════════════════════════════════════════
void main() {
  WidgetsFlutterBinding.ensureInitialized();
  if (Platform.isWindows || Platform.isLinux || Platform.isMacOS) {
    sqfliteFfiInit();
    databaseFactory = databaseFactoryFfi;
  }
  runApp(const StockMasterPro());
}

// ══════════════════════════════════════════════════════════════════════════════
// App Root
// ══════════════════════════════════════════════════════════════════════════════
class StockMasterPro extends StatefulWidget {
  const StockMasterPro({super.key});
  @override
  State<StockMasterPro> createState() => _StockMasterProState();
}

class _StockMasterProState extends State<StockMasterPro> {
  bool isDarkMode = false;
  bool isLoggedIn = false;
  String adminUser = "admin";
  String adminPass = "123";
  List<Map<String, dynamic>> systemLogs = [];

  @override
  void initState() {
    super.initState();
    _loadSettings();
    _loadLogs();
  }

  Future<void> _loadSettings() async {
    final settings = await DatabaseHelper.getAllSettings();
    setState(() {
      adminUser = settings['username'] ?? 'admin';
      adminPass = settings['password'] ?? '123';
      isDarkMode = (settings['darkMode'] ?? 'false') == 'true';
      AppStrings.lang = settings['language'] ?? 'ar';
    });
  }

  Future<void> _loadLogs() async {
    final logs = await DatabaseHelper.getLogs();
    setState(() {
      systemLogs = logs.map((log) => {
        "msg": log['message'],
        "time": DateTime.parse(log['timestamp']).hour.toString() + ":" + DateTime.parse(log['timestamp']).minute.toString().padLeft(2, '0'),
        "icon": _getIconForType(log['type']),
        "color": _getColorForType(log['type']),
      }).toList();
    });
  }

  IconData _getIconForType(String type) {
    switch (type) {
      case 'add': return Icons.add;
      case 'edit': return Icons.edit;
      case 'delete': return Icons.delete;
      case 'sell': return Icons.shopping_cart;
      case 'buy': return Icons.add_shopping_cart;
      default: return Icons.info;
    }
  }

  Color _getColorForType(String type) {
    switch (type) {
      case 'add': return Colors.green;
      case 'edit': return Colors.blue;
      case 'delete': return Colors.red;
      case 'sell': return Colors.orange;
      case 'buy': return Colors.purple;
      default: return Colors.grey;
    }
  }

  void addLog(String message, IconData icon, Color color) {
    final type = _getTypeFromIcon(icon);
    DatabaseHelper.insertLog(type, message, null);
    setState(() {
      systemLogs.insert(0, {
        "msg": message,
        "time":
            "${DateTime.now().hour}:${DateTime.now().minute.toString().padLeft(2, '0')}",
        "icon": icon,
        "color": color,
      });
    });
  }

  String _getTypeFromIcon(IconData icon) {
    if (icon == Icons.add) return 'add';
    if (icon == Icons.edit) return 'edit';
    if (icon == Icons.delete) return 'delete';
    if (icon == Icons.shopping_cart) return 'sell';
    if (icon == Icons.add_shopping_cart) return 'buy';
    return 'info';
  }

  void _onLangChanged(String lang) {
    setState(() => AppStrings.lang = lang);
    DatabaseHelper.setSetting('language', lang);
  }

  @override
  Widget build(BuildContext context) {
    final isRtl = AppStrings.lang == "ar";
    return Directionality(
      textDirection: isRtl ? TextDirection.rtl : TextDirection.ltr,
      child: MaterialApp(
        debugShowCheckedModeBanner: false,
        themeMode: isDarkMode ? ThemeMode.dark : ThemeMode.light,
        theme: ThemeData(
          useMaterial3: true,
          brightness: Brightness.light,
          colorScheme: const ColorScheme.light(
            primary: Color(0xFF1E3A5F),
            secondary: Color(0xFF4FC3F7),
            surface: Color(0xFFFFFFFF),
            background: Color(0xFFF0F4FF),
          ),
          scaffoldBackgroundColor: const Color(0xFFF0F4FF),
          cardColor: Colors.white,
          appBarTheme: const AppBarTheme(
              backgroundColor: Colors.transparent, elevation: 0),
        ),
        darkTheme: ThemeData(
          useMaterial3: true,
          brightness: Brightness.dark,
          colorScheme: const ColorScheme.dark(
            primary: Color(0xFF00E5FF),
            secondary: Color(0xFF00BCD4),
            surface: Color(0xFF111827),
            background: Color(0xFF0A0E1A),
          ),
          scaffoldBackgroundColor: const Color(0xFF0A0E1A),
          cardColor: const Color(0xFF111827),
          appBarTheme: const AppBarTheme(
              backgroundColor: Colors.transparent, elevation: 0),
        ),
        home: isLoggedIn
            ? MainNavigation(
                isDark: isDarkMode,
                onThemeChanged: (v) async {
                  setState(() => isDarkMode = v);
                  await DatabaseHelper.setSetting('darkMode', v.toString());
                },
                onLogout: () {
                  setState(() => isLoggedIn = false);
                  systemLogs.clear();
                },
                adminUser: adminUser,
                adminPass: adminPass,
                logs: systemLogs,
                onProfileUpdate: (u, p) async {
                  setState(() {
                    adminUser = u;
                    adminPass = p;
                  });
                  await DatabaseHelper.setSetting('username', u);
                  await DatabaseHelper.setSetting('password', p);
                  addLog(AppStrings.t("profileUpdated"), Icons.security_rounded,
                      Colors.green);
                },
                addLog: addLog,
                currentLang: AppStrings.lang,
                onLangChanged: _onLangChanged,
              )
            : LoginScreen(
                correctUser: adminUser,
                correctPass: adminPass,
                onLoginSuccess: () {
                  setState(() => isLoggedIn = true);
                  addLog(AppStrings.t("loggedIn"), Icons.login_rounded,
                      Colors.blue);
                },
              ),
      ),
    );
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// 🔐 Login Screen — Full Animated
// ══════════════════════════════════════════════════════════════════════════════
class LoginScreen extends StatefulWidget {
  final String correctUser, correctPass;
  final VoidCallback onLoginSuccess;
  const LoginScreen(
      {super.key,
      required this.correctUser,
      required this.correctPass,
      required this.onLoginSuccess});
  @override
  State<LoginScreen> createState() => _LoginScreenState();
}

class _LoginScreenState extends State<LoginScreen>
    with TickerProviderStateMixin {
  final TextEditingController uController = TextEditingController();
  final TextEditingController pController = TextEditingController();
  bool _obscure = true;
  bool _isLoading = false;

  late AnimationController _logoController;
  late AnimationController _formController;
  late AnimationController _bgController;
  late AnimationController _particleController;

  late Animation<double> _logoScale;
  late Animation<double> _logoRotate;
  late Animation<double> _formSlide;
  late Animation<double> _formFade;
  late Animation<double> _bgAnim;

  @override
  void initState() {
    super.initState();
    _bgController =
        AnimationController(vsync: this, duration: const Duration(seconds: 8))
          ..repeat(reverse: true);
    _particleController =
        AnimationController(vsync: this, duration: const Duration(seconds: 4))
          ..repeat();

    _logoController = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 1200));
    _logoScale = Tween<double>(begin: 0.0, end: 1.0).animate(
        CurvedAnimation(parent: _logoController, curve: Curves.elasticOut));
    _logoRotate = Tween<double>(begin: -0.3, end: 0.0).animate(
        CurvedAnimation(parent: _logoController, curve: Curves.easeOutBack));

    _formController = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 900));
    _formSlide = Tween<double>(begin: 80, end: 0).animate(
        CurvedAnimation(parent: _formController, curve: Curves.easeOutCubic));
    _formFade = Tween<double>(begin: 0, end: 1).animate(
        CurvedAnimation(parent: _formController, curve: Curves.easeIn));
    _bgAnim = Tween<double>(begin: 0, end: 1).animate(_bgController);

    Future.delayed(
        const Duration(milliseconds: 300), () => _logoController.forward());
    Future.delayed(
        const Duration(milliseconds: 800), () => _formController.forward());
  }

  @override
  void dispose() {
    _logoController.dispose();
    _formController.dispose();
    _bgController.dispose();
    _particleController.dispose();
    uController.dispose();
    pController.dispose();
    super.dispose();
  }

  void _doLogin() async {
    if (uController.text == widget.correctUser &&
        pController.text == widget.correctPass) {
      setState(() => _isLoading = true);
      await Future.delayed(const Duration(milliseconds: 1200));
      widget.onLoginSuccess();
    } else {
      ScaffoldMessenger.of(context).showSnackBar(
        SnackBar(
          content: Row(children: [
            const Icon(Icons.error_outline, color: Colors.white),
            const SizedBox(width: 10),
            Text(AppStrings.t("wrongLogin")),
          ]),
          backgroundColor: Colors.red.shade700,
          behavior: SnackBarBehavior.floating,
          shape:
              RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
        ),
      );
    }
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      body: AnimatedBuilder(
        animation: _bgAnim,
        builder: (context, _) => Container(
          decoration: BoxDecoration(
            gradient: LinearGradient(
              colors: [
                Color.lerp(const Color(0xFF0D1B2A), const Color(0xFF1A237E),
                    _bgAnim.value)!,
                Color.lerp(const Color(0xFF1E3A5F), const Color(0xFF0A0E1A),
                    _bgAnim.value)!,
                Color.lerp(const Color(0xFF16213E), const Color(0xFF0D47A1),
                    _bgAnim.value)!,
              ],
              begin: Alignment.topLeft,
              end: Alignment.bottomRight,
            ),
          ),
          child: Stack(
            children: [
              // Floating particles
              AnimatedBuilder(
                animation: _particleController,
                builder: (context, _) => CustomPaint(
                  painter: _ParticlePainter(_particleController.value),
                  size: Size.infinite,
                ),
              ),
              // Main content
              Center(
                child: SingleChildScrollView(
                  padding: const EdgeInsets.all(30),
                  child: Column(
                    mainAxisAlignment: MainAxisAlignment.center,
                    children: [
                      // Logo animated
                      AnimatedBuilder(
                        animation: _logoController,
                        builder: (context, _) => Transform.scale(
                          scale: _logoScale.value,
                          child: Transform.rotate(
                            angle: _logoRotate.value,
                            child: Column(children: [
                              Container(
                                width: 110,
                                height: 110,
                                decoration: BoxDecoration(
                                  shape: BoxShape.circle,
                                  gradient: const LinearGradient(
                                    colors: [
                                      Color(0xFF4FC3F7),
                                      Color(0xFF0288D1)
                                    ],
                                    begin: Alignment.topLeft,
                                    end: Alignment.bottomRight,
                                  ),
                                  boxShadow: [
                                    BoxShadow(
                                        color: const Color(0xFF4FC3F7)
                                            .withOpacity(0.5),
                                        blurRadius: 30,
                                        spreadRadius: 5),
                                  ],
                                ),
                                child: const Icon(Icons.inventory_2_rounded,
                                    size: 60, color: Colors.white),
                              ),
                              const SizedBox(height: 20),
                              ShaderMask(
                                shaderCallback: (bounds) =>
                                    const LinearGradient(
                                  colors: [Color(0xFF4FC3F7), Colors.white],
                                ).createShader(bounds),
                                child: Text(
                                  AppStrings.t("appName"),
                                  style: const TextStyle(
                                      fontSize: 32,
                                      fontWeight: FontWeight.w900,
                                      color: Colors.white,
                                      letterSpacing: 2),
                                ),
                              ),
                              const SizedBox(height: 6),
                              Text(
                                AppStrings.t("tagline"),
                                style: TextStyle(
                                    fontSize: 14,
                                    color: Colors.white.withOpacity(0.6),
                                    letterSpacing: 1),
                              ),
                            ]),
                          ),
                        ),
                      ),
                      const SizedBox(height: 40),
                      // Form animated
                      AnimatedBuilder(
                        animation: _formController,
                        builder: (context, _) => Transform.translate(
                          offset: Offset(0, _formSlide.value),
                          child: Opacity(
                            opacity: _formFade.value,
                            child: Container(
                              padding: const EdgeInsets.all(30),
                              decoration: BoxDecoration(
                                color: Colors.white.withOpacity(0.08),
                                borderRadius: BorderRadius.circular(28),
                                border: Border.all(
                                    color: Colors.white.withOpacity(0.15),
                                    width: 1.5),
                                boxShadow: [
                                  BoxShadow(
                                      color: Colors.black.withOpacity(0.3),
                                      blurRadius: 30),
                                ],
                              ),
                              child: Column(children: [
                                Text(
                                  AppStrings.t("login"),
                                  style: const TextStyle(
                                      fontSize: 22,
                                      fontWeight: FontWeight.bold,
                                      color: Colors.white),
                                ),
                                const SizedBox(height: 28),
                                _buildGlassField(
                                  controller: uController,
                                  label: AppStrings.t("username"),
                                  icon: Icons.person_outline_rounded,
                                ),
                                const SizedBox(height: 16),
                                _buildGlassField(
                                  controller: pController,
                                  label: AppStrings.t("password"),
                                  icon: Icons.lock_outline_rounded,
                                  obscure: _obscure,
                                  suffixIcon: IconButton(
                                    icon: Icon(
                                        _obscure
                                            ? Icons.visibility_off
                                            : Icons.visibility,
                                        color: Colors.white60),
                                    onPressed: () =>
                                        setState(() => _obscure = !_obscure),
                                  ),
                                ),
                                const SizedBox(height: 28),
                                SizedBox(
                                  width: double.infinity,
                                  height: 56,
                                  child: _isLoading
                                      ? Container(
                                          decoration: BoxDecoration(
                                            borderRadius:
                                                BorderRadius.circular(16),
                                            gradient: const LinearGradient(
                                                colors: [
                                                  Color(0xFF4FC3F7),
                                                  Color(0xFF0288D1)
                                                ]),
                                          ),
                                          child: const Center(
                                              child: CircularProgressIndicator(
                                                  color: Colors.white,
                                                  strokeWidth: 3)),
                                        )
                                      : DecoratedBox(
                                          decoration: BoxDecoration(
                                            borderRadius:
                                                BorderRadius.circular(16),
                                            gradient: const LinearGradient(
                                                colors: [
                                                  Color(0xFF4FC3F7),
                                                  Color(0xFF0288D1)
                                                ]),
                                            boxShadow: [
                                              BoxShadow(
                                                  color: const Color(0xFF4FC3F7)
                                                      .withOpacity(0.4),
                                                  blurRadius: 15,
                                                  offset: const Offset(0, 6))
                                            ],
                                          ),
                                          child: ElevatedButton(
                                            onPressed: _doLogin,
                                            style: ElevatedButton.styleFrom(
                                              backgroundColor:
                                                  Colors.transparent,
                                              shadowColor: Colors.transparent,
                                              shape: RoundedRectangleBorder(
                                                  borderRadius:
                                                      BorderRadius.circular(
                                                          16)),
                                            ),
                                            child: Text(AppStrings.t("enter"),
                                                style: const TextStyle(
                                                    fontSize: 18,
                                                    fontWeight: FontWeight.bold,
                                                    color: Colors.white)),
                                          ),
                                        ),
                                ),
                              ]),
                            ),
                          ),
                        ),
                      ),
                    ],
                  ),
                ),
              ),
            ],
          ),
        ),
      ),
    );
  }

  Widget _buildGlassField({
    required TextEditingController controller,
    required String label,
    required IconData icon,
    bool obscure = false,
    Widget? suffixIcon,
  }) {
    return Container(
      decoration: BoxDecoration(
        color: Colors.white.withOpacity(0.1),
        borderRadius: BorderRadius.circular(14),
        border: Border.all(color: Colors.white.withOpacity(0.2)),
      ),
      child: TextField(
        controller: controller,
        obscureText: obscure,
        style: const TextStyle(color: Colors.white),
        onSubmitted: (_) => _doLogin(),
        decoration: InputDecoration(
          labelText: label,
          labelStyle: TextStyle(color: Colors.white.withOpacity(0.7)),
          prefixIcon: Icon(icon, color: Colors.white60),
          suffixIcon: suffixIcon,
          border: InputBorder.none,
          contentPadding:
              const EdgeInsets.symmetric(vertical: 18, horizontal: 16),
        ),
      ),
    );
  }
}

// Particle painter for login background
class _ParticlePainter extends CustomPainter {
  final double progress;
  static final List<_Particle> _particles =
      List.generate(30, (i) => _Particle(i));

  _ParticlePainter(this.progress);

  @override
  void paint(Canvas canvas, Size size) {
    for (final p in _particles) {
      final x = (p.x + progress * p.speed * 0.3) % 1.0;
      final y = (p.y + progress * p.speed * 0.15) % 1.0;
      final paint = Paint()
        ..color = Colors.white.withOpacity(p.opacity *
            (0.5 + 0.5 * math.sin(progress * math.pi * 2 + p.phase)))
        ..maskFilter = const MaskFilter.blur(BlurStyle.normal, 2);
      canvas.drawCircle(
          Offset(x * size.width, y * size.height), p.radius, paint);
    }
  }

  @override
  bool shouldRepaint(_ParticlePainter old) => true;
}

class _Particle {
  late double x, y, radius, opacity, speed, phase;
  _Particle(int seed) {
    final r = math.Random(seed * 31337);
    x = r.nextDouble();
    y = r.nextDouble();
    radius = r.nextDouble() * 2.5 + 0.5;
    opacity = r.nextDouble() * 0.4 + 0.1;
    speed = r.nextDouble() * 0.5 + 0.1;
    phase = r.nextDouble() * math.pi * 2;
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// Product Model
// ══════════════════════════════════════════════════════════════════════════════
class Product {
  String id, name, imageUrl;
  int stock;
  double buyPrice, sellPrice;
  Product(
      {required this.id,
      required this.name,
      required this.imageUrl,
      this.stock = 0,
      required this.buyPrice,
      required this.sellPrice});
}

// ══════════════════════════════════════════════════════════════════════════════
// Database Helper
// ══════════════════════════════════════════════════════════════════════════════
class DatabaseHelper {
  static Database? _database;
  static const String dbName = 'stockmaster.db';

  static Future<Database> get database async {
    if (_database != null) return _database!;
    _database = await _initDatabase();
    return _database!;
  }

  static Future<Database> _initDatabase() async {
    final directory = await getApplicationDocumentsDirectory();
    final path = '${directory.path}/$dbName';
    return await openDatabase(
      path,
      version: 1,
      onCreate: _onCreate,
    );
  }

  static Future<void> _onCreate(Database db, int version) async {
    await db.execute('''
      CREATE TABLE products (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        imageUrl TEXT,
        stock INTEGER NOT NULL DEFAULT 0,
        buyPrice REAL NOT NULL,
        sellPrice REAL NOT NULL
      )
    ''');

    await db.execute('''
      CREATE TABLE logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT NOT NULL,
        type TEXT NOT NULL,
        message TEXT NOT NULL,
        details TEXT
      )
    ''');

    await db.execute('''
      CREATE TABLE settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
      )
    ''');

    // Insert default settings
    await db.insert('settings', {'key': 'username', 'value': 'admin'});
    await db.insert('settings', {'key': 'password', 'value': '123'});
    await db.insert('settings', {'key': 'darkMode', 'value': 'false'});
    await db.insert('settings', {'key': 'notifications', 'value': 'true'});
    await db.insert('settings', {'key': 'language', 'value': 'ar'});
  }

  // Products CRUD
  static Future<List<Product>> getProducts() async {
    final db = await database;
    final List<Map<String, dynamic>> maps = await db.query('products');
    return List.generate(maps.length, (i) {
      return Product(
        id: maps[i]['id'],
        name: maps[i]['name'],
        imageUrl: maps[i]['imageUrl'] ?? '',
        stock: maps[i]['stock'],
        buyPrice: maps[i]['buyPrice'],
        sellPrice: maps[i]['sellPrice'],
      );
    });
  }

  static Future<void> insertProduct(Product product) async {
    final db = await database;
    await db.insert('products', {
      'id': product.id,
      'name': product.name,
      'imageUrl': product.imageUrl,
      'stock': product.stock,
      'buyPrice': product.buyPrice,
      'sellPrice': product.sellPrice,
    });
  }

  static Future<void> updateProduct(Product product) async {
    final db = await database;
    await db.update(
      'products',
      {
        'name': product.name,
        'imageUrl': product.imageUrl,
        'stock': product.stock,
        'buyPrice': product.buyPrice,
        'sellPrice': product.sellPrice,
      },
      where: 'id = ?',
      whereArgs: [product.id],
    );
  }

  static Future<void> deleteProduct(String id) async {
    final db = await database;
    await db.delete('products', where: 'id = ?', whereArgs: [id]);
  }

  static Future<void> updateProductStock(String id, int newStock) async {
    final db = await database;
    await db.update(
      'products',
      {'stock': newStock},
      where: 'id = ?',
      whereArgs: [id],
    );
  }

  static Future<void> _clearAllProducts() async {
    final db = await database;
    await db.delete('products');
  }

  // Logs
  static Future<List<Map<String, dynamic>>> getLogs() async {
    final db = await database;
    return await db.query('logs', orderBy: 'timestamp DESC');
  }

  static Future<void> insertLog(String type, String message, String? details) async {
    final db = await database;
    await db.insert('logs', {
      'timestamp': DateTime.now().toIso8601String(),
      'type': type,
      'message': message,
      'details': details,
    });
  }

  static Future<void> clearLogs() async {
    final db = await database;
    await db.delete('logs');
  }

  // Settings
  static Future<String?> getSetting(String key) async {
    final db = await database;
    final List<Map<String, dynamic>> result = await db.query(
      'settings',
      where: 'key = ?',
      whereArgs: [key],
    );
    if (result.isNotEmpty) {
      return result.first['value'];
    }
    return null;
  }

  static Future<void> setSetting(String key, String value) async {
    final db = await database;
    await db.insert(
      'settings',
      {'key': key, 'value': value},
      conflictAlgorithm: ConflictAlgorithm.replace,
    );
  }

  static Future<Map<String, String>> getAllSettings() async {
    final db = await database;
    final List<Map<String, dynamic>> result = await db.query('settings');
    return Map.fromEntries(result.map((e) => MapEntry(e['key'], e['value'])));
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// Safe Network Image
// ══════════════════════════════════════════════════════════════════════════════
class SafeNetworkImage extends StatelessWidget {
  final String url;
  final double width, height, iconSize;
  final BoxFit fit;
  const SafeNetworkImage(
      {super.key,
      required this.url,
      this.width = 40,
      this.height = 40,
      this.fit = BoxFit.cover,
      this.iconSize = 24});

  bool get _valid {
    if (url.trim().isEmpty) return false;
    try {
      final u = Uri.parse(url.trim());
      return u.hasScheme &&
          (u.scheme == 'http' || u.scheme == 'https') &&
          u.host.isNotEmpty;
    } catch (_) {
      return false;
    }
  }

  @override
  Widget build(BuildContext context) {
    final cs = Theme.of(context).colorScheme;
    final placeholder = Container(
      width: width,
      height: height,
      decoration: BoxDecoration(
          color: cs.onSurface.withOpacity(0.08),
          borderRadius: BorderRadius.circular(8)),
      child: Icon(Icons.image_not_supported_outlined,
          size: iconSize, color: cs.onSurface.withOpacity(0.4)),
    );
    if (!_valid) return placeholder;
    return Image.network(
      url.trim(),
      width: width,
      height: height,
      fit: fit,
      headers: const {},
      loadingBuilder: (_, child, progress) =>
          progress == null ? child : placeholder,
      errorBuilder: (_, __, ___) => placeholder,
    );
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// MainNavigation
// ══════════════════════════════════════════════════════════════════════════════
class MainNavigation extends StatefulWidget {
  final bool isDark;
  final Function(bool) onThemeChanged;
  final VoidCallback onLogout;
  final String adminUser, adminPass, currentLang;
  final List<Map<String, dynamic>> logs;
  final Function(String, String) onProfileUpdate;
  final Function(String, IconData, Color) addLog;
  final Function(String) onLangChanged;

  const MainNavigation({
    super.key,
    required this.isDark,
    required this.onThemeChanged,
    required this.onLogout,
    required this.adminUser,
    required this.adminPass,
    required this.onProfileUpdate,
    required this.logs,
    required this.addLog,
    required this.currentLang,
    required this.onLangChanged,
  });

  @override
  State<MainNavigation> createState() => _MainNavigationState();
}

class _MainNavigationState extends State<MainNavigation>
    with TickerProviderStateMixin {
  int _currentIndex = 0;
  String searchQuery = "";
  final FocusNode _searchFocusNode = FocusNode();
  bool _notificationsEnabled = true;

  late AnimationController _navController;
  late AnimationController _pageController;

  List<Product> inventory = [];

  @override
  void initState() {
    super.initState();
    _navController = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 400));
    _pageController = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 350));
    _pageController.forward();
    _loadData();
  }

  Future<void> _loadData() async {
    final products = await DatabaseHelper.getProducts();
    final notif = await DatabaseHelper.getSetting('notifications');
    setState(() {
      inventory = products;
      _notificationsEnabled = (notif ?? 'true') == 'true';
    });
    // If no products, add sample data
    if (inventory.isEmpty) {
      final samples = [
        Product(
            id: "IP15",
            name: "iPhone 15 Pro",
            stock: 12,
            buyPrice: 900,
            sellPrice: 1100,
            imageUrl:
                "https://m.media-amazon.com/images/I/61bK6PMOC3L._AC_SX679_.jpg"),
        Product(
            id: "SNY2",
            name: "Sony Headphones",
            stock: 3,
            buyPrice: 200,
            sellPrice: 350,
            imageUrl:
                "https://m.media-amazon.com/images/I/71o8Q5XJS5L._AC_SX679_.jpg"),
        Product(
            id: "MAC3",
            name: "MacBook M3",
            stock: 15,
            buyPrice: 1200,
            sellPrice: 1500,
            imageUrl:
                "https://m.media-amazon.com/images/I/61lYIKRsEKL._AC_SX679_.jpg"),
      ];
      for (final p in samples) {
        await DatabaseHelper.insertProduct(p);
      }
      setState(() {
        inventory = samples;
      });
    }
  }

  @override
  void dispose() {
    _navController.dispose();
    _pageController.dispose();
    _searchFocusNode.dispose();
    super.dispose();
  }

  void _switchPage(int idx) {
    _pageController.reverse().then((_) {
      setState(() => _currentIndex = idx);
      _pageController.forward();
    });
  }

  // ── Gradient background for all pages ──────────────────────────────────────
  List<Color> get _bgColors => widget.isDark
      ? [
          const Color(0xFF0A0E1A),
          const Color(0xFF0D1B2A),
          const Color(0xFF0A1628)
        ]
      : [
          const Color(0xFF1E3A5F),
          const Color(0xFF16213E),
          const Color(0xFF0D2137)
        ];

  Widget _gradientBg({required Widget child}) => Container(
        decoration: BoxDecoration(
          gradient: LinearGradient(
              colors: _bgColors,
              begin: Alignment.topLeft,
              end: Alignment.bottomRight),
        ),
        child: child,
      );

  // ── Export Excel ───────────────────────────────────────────────────────────
  Future<String?> exportToExcel() async {
    try {
      final excelFile = Excel.createExcel();

      // Sheet 1 — Products
      final prodSheet = excelFile['المنتجات'];
      prodSheet.appendRow([
        TextCellValue("اسم المنتج"),
        TextCellValue("الكود"),
        TextCellValue("المخزون"),
        TextCellValue("سعر الشراء"),
        TextCellValue("سعر البيع"),
        TextCellValue("قيمة المخزون (شراء)"),
        TextCellValue("الربح المتوقع")
      ]);
      for (var p in inventory) {
        prodSheet.appendRow([
          TextCellValue(p.name),
          TextCellValue(p.id),
          TextCellValue(p.stock.toString()),
          TextCellValue(p.buyPrice.toString()),
          TextCellValue(p.sellPrice.toString()),
          TextCellValue((p.stock * p.buyPrice).toString()),
          TextCellValue((p.stock * (p.sellPrice - p.buyPrice)).toString()),
        ]);
      }

      // Sheet 2 — Summary
      final summarySheet = excelFile['الإحصائيات'];
      final totalBuy = inventory.fold(0.0, (s, p) => s + p.stock * p.buyPrice);
      final totalSell =
          inventory.fold(0.0, (s, p) => s + p.stock * p.sellPrice);
      final profit = totalSell - totalBuy;
      final totalUnits = inventory.fold(0, (s, p) => s + p.stock);
      final lowStock = inventory.where((p) => p.stock < 5).length;

      summarySheet
          .appendRow([TextCellValue("البيان"), TextCellValue("القيمة")]);
      summarySheet.appendRow([
        TextCellValue("إجمالي قيمة المخزون (شراء)"),
        TextCellValue("\$${totalBuy.toInt()}")
      ]);
      summarySheet.appendRow([
        TextCellValue("إجمالي قيمة المخزون (بيع)"),
        TextCellValue("\$${totalSell.toInt()}")
      ]);
      summarySheet.appendRow([
        TextCellValue("الأرباح المتوقعة"),
        TextCellValue("\$${profit.toInt()}")
      ]);
      summarySheet.appendRow([
        TextCellValue("هامش الربح"),
        TextCellValue(totalSell > 0
            ? "${(profit / totalSell * 100).toStringAsFixed(1)}%"
            : "0%")
      ]);
      summarySheet.appendRow([
        TextCellValue("إجمالي القطع"),
        TextCellValue(totalUnits.toString())
      ]);
      summarySheet.appendRow([
        TextCellValue("عدد المنتجات"),
        TextCellValue(inventory.length.toString())
      ]);
      summarySheet.appendRow([
        TextCellValue("منتجات بمخزون منخفض"),
        TextCellValue(lowStock.toString())
      ]);
      summarySheet.appendRow([
        TextCellValue("الخسائر المحتملة (15%)"),
        TextCellValue("\$${(totalBuy * 0.15).toInt()}")
      ]);

      // Sheet 3 — Low stock
      final lowSheet = excelFile['تحذيرات المخزون'];
      lowSheet.appendRow([
        TextCellValue("المنتج"),
        TextCellValue("المخزون المتبقي"),
        TextCellValue("الحالة")
      ]);
      for (var p in inventory.where((p) => p.stock < 5)) {
        lowSheet.appendRow([
          TextCellValue(p.name),
          TextCellValue(p.stock.toString()),
          TextCellValue("⚠️ مخزون منخفض")
        ]);
      }

      // Sheet 4 — Logs
      final logSheet = excelFile['سجل العمليات'];
      logSheet.appendRow([TextCellValue("الوقت"), TextCellValue("العملية")]);
      for (var log in widget.logs) {
        logSheet.appendRow([
          TextCellValue(log['time'].toString()),
          TextCellValue(log['msg'].toString())
        ]);
      }

      // Delete default sheet
      excelFile.delete('Sheet1');

      final dir = await getApplicationDocumentsDirectory();
      final path =
          "${dir.path}/StockMaster_Report_${DateTime.now().millisecondsSinceEpoch}.xlsx";
      final file = File(path);
      final bytes = excelFile.save();
      if (bytes != null) {
        await file.writeAsBytes(bytes);
        return path;
      }
    } catch (e) {
      return null;
    }
    return null;
  }

  @override
  Widget build(BuildContext context) {
    final pages = [
      _buildDashboard(),
      _buildInventoryList(),
      _buildReports(),
      _buildSettings()
    ];
    return Scaffold(
      body: AnimatedBuilder(
        animation: _pageController,
        builder: (context, _) => FadeTransition(
          opacity: _pageController,
          child: SlideTransition(
            position:
                Tween<Offset>(begin: const Offset(0, 0.03), end: Offset.zero)
                    .animate(CurvedAnimation(
                        parent: _pageController, curve: Curves.easeOut)),
            child: pages[_currentIndex],
          ),
        ),
      ),
      bottomNavigationBar: _buildNavBar(),
    );
  }

  Widget _buildNavBar() {
    final isDark = widget.isDark;
    return Container(
      decoration: BoxDecoration(
        gradient: LinearGradient(
          colors: isDark
              ? [const Color(0xFF111827), const Color(0xFF0D1B2A)]
              : [const Color(0xFF16213E), const Color(0xFF1E3A5F)],
          begin: Alignment.topCenter,
          end: Alignment.bottomCenter,
        ),
        border: Border(top: BorderSide(color: Colors.white.withOpacity(0.1))),
        boxShadow: [
          BoxShadow(color: Colors.black.withOpacity(0.3), blurRadius: 20)
        ],
      ),
      child: NavigationBar(
        backgroundColor: Colors.transparent,
        indicatorColor: const Color(0xFF4FC3F7).withOpacity(0.2),
        selectedIndex: _currentIndex,
        onDestinationSelected: _switchPage,
        labelBehavior: NavigationDestinationLabelBehavior.alwaysShow,
        destinations: [
          _navDest(Icons.dashboard_rounded, Icons.dashboard_outlined,
              AppStrings.t("home")),
          _navDest(Icons.inventory_2_rounded, Icons.inventory_2_outlined,
              AppStrings.t("warehouse")),
          _navDest(Icons.bar_chart_rounded, Icons.bar_chart_outlined,
              AppStrings.t("reports")),
          _navDest(Icons.settings_rounded, Icons.settings_outlined,
              AppStrings.t("settings")),
        ],
      ),
    );
  }

  NavigationDestination _navDest(
      IconData selected, IconData unselected, String label) {
    return NavigationDestination(
      icon: Icon(unselected, color: Colors.white54),
      selectedIcon: Icon(selected, color: const Color(0xFF4FC3F7)),
      label: label,
    );
  }

  // ══════════════════════════════════════════════════════════════════════════
  // 🏠 Dashboard
  // ══════════════════════════════════════════════════════════════════════════
  Widget _buildDashboard() {
    final totalValue = inventory.fold(0.0, (s, p) => s + p.stock * p.buyPrice);
    final lowStock = inventory.where((p) => p.stock < 5).length;
    final totalUnits = inventory.fold(0, (s, p) => s + p.stock);

    return _gradientBg(
      child: SafeArea(
        child: SingleChildScrollView(
          padding: const EdgeInsets.all(20),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              // Header row with user icon
              _buildDashboardHeader(),
              const SizedBox(height: 20),
              // Search
              _buildSearchSection(),
              const SizedBox(height: 24),
              // Stats grid
              _AnimatedEntrance(
                  delay: 100,
                  child: _buildStatsGrid(totalValue, lowStock, totalUnits)),
              const SizedBox(height: 24),
              // Quick products preview
              _AnimatedEntrance(delay: 300, child: _buildQuickProducts()),
            ],
          ),
        ),
      ),
    );
  }

  Widget _buildDashboardHeader() {
    return _AnimatedEntrance(
      delay: 0,
      child: Row(
        mainAxisAlignment: MainAxisAlignment.spaceBetween,
        children: [
          Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            Text(AppStrings.t("hello") + ", ${widget.adminUser} 👋",
                style: TextStyle(
                    fontSize: 14, color: Colors.white.withOpacity(0.7))),
            const SizedBox(height: 4),
            ShaderMask(
              shaderCallback: (b) => const LinearGradient(
                  colors: [Color(0xFF4FC3F7), Colors.white]).createShader(b),
              child: Text(AppStrings.t("appName"),
                  style: const TextStyle(
                      fontSize: 24,
                      fontWeight: FontWeight.w900,
                      color: Colors.white)),
            ),
          ]),
          Row(children: [
            // Notification bell
            _GlassButton(
              icon: Icons.notifications_outlined,
              badge: inventory.any((p) => p.stock < 5) && _notificationsEnabled
                  ? inventory.where((p) => p.stock < 5).length
                  : 0,
              onTap: _showNotifications,
            ),
            const SizedBox(width: 10),
            // User profile icon
            GestureDetector(
              onTap: _showProfileEditDialog,
              child: Container(
                width: 44,
                height: 44,
                decoration: BoxDecoration(
                  shape: BoxShape.circle,
                  gradient: const LinearGradient(
                      colors: [Color(0xFF4FC3F7), Color(0xFF0288D1)]),
                  boxShadow: [
                    BoxShadow(
                        color: const Color(0xFF4FC3F7).withOpacity(0.4),
                        blurRadius: 12)
                  ],
                ),
                child: Center(
                  child: Text(
                    widget.adminUser.isNotEmpty
                        ? widget.adminUser[0].toUpperCase()
                        : "A",
                    style: const TextStyle(
                        color: Colors.white,
                        fontWeight: FontWeight.bold,
                        fontSize: 18),
                  ),
                ),
              ),
            ),
          ]),
        ],
      ),
    );
  }

  Widget _buildStatsGrid(double totalValue, int lowStock, int totalUnits) {
    return Column(children: [
      Row(children: [
        Expanded(
            child: _StatCard(
                title: AppStrings.t("totalValue"),
                value: "\$${totalValue.toInt()}",
                icon: Icons.payments_rounded,
                color: const Color(0xFF4FC3F7),
                onTap: () => _showDetailSheet("value",
                    AppStrings.t("totalValue"), const Color(0xFF4FC3F7)))),
        const SizedBox(width: 12),
        Expanded(
            child: _StatCard(
                title: AppStrings.t("lowStockAlert"),
                value: "$lowStock ${AppStrings.t("products")}",
                icon: Icons.warning_amber_rounded,
                color: Colors.orange,
                onTap: () => _showDetailSheet("low_stock",
                    AppStrings.t("lowStockAlert"), Colors.orange))),
      ]),
      const SizedBox(height: 12),
      Row(children: [
        Expanded(
            child: _StatCard(
                title: AppStrings.t("categories"),
                value: "${inventory.length} ${AppStrings.t("models")}",
                icon: Icons.grid_view_rounded,
                color: Colors.tealAccent,
                onTap: () => _showDetailSheet("categories",
                    AppStrings.t("categories"), Colors.tealAccent))),
        const SizedBox(width: 12),
        Expanded(
            child: _StatCard(
                title: AppStrings.t("totalPieces"),
                value: "$totalUnits ${AppStrings.t("pieces")}",
                icon: Icons.inventory_2_rounded,
                color: const Color(0xFFCE93D8),
                onTap: () => _showDetailSheet("total_pieces",
                    AppStrings.t("totalPieces"), const Color(0xFFCE93D8)))),
      ]),
    ]);
  }

  Widget _buildQuickProducts() {
    if (inventory.isEmpty) return const SizedBox.shrink();
    return Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
      Text(AppStrings.t("manageWarehouse"),
          style: const TextStyle(
              color: Colors.white70,
              fontSize: 14,
              fontWeight: FontWeight.w600)),
      const SizedBox(height: 12),
      SizedBox(
        height: 100,
        child: ListView.separated(
          scrollDirection: Axis.horizontal,
          itemCount: inventory.length,
          separatorBuilder: (_, __) => const SizedBox(width: 12),
          itemBuilder: (context, i) {
            final p = inventory[i];
            return GestureDetector(
              onTap: () => _showProductDetails(p),
              child: AnimatedContainer(
                duration: const Duration(milliseconds: 300),
                width: 160,
                padding: const EdgeInsets.all(12),
                decoration: BoxDecoration(
                  color: Colors.white.withOpacity(0.08),
                  borderRadius: BorderRadius.circular(16),
                  border: Border.all(
                      color: p.stock < 5
                          ? Colors.orange.withOpacity(0.5)
                          : Colors.white.withOpacity(0.1)),
                ),
                child: Row(children: [
                  ClipRRect(
                      borderRadius: BorderRadius.circular(8),
                      child: SafeNetworkImage(
                          url: p.imageUrl, width: 40, height: 40)),
                  const SizedBox(width: 10),
                  Expanded(
                      child: Column(
                          crossAxisAlignment: CrossAxisAlignment.start,
                          mainAxisAlignment: MainAxisAlignment.center,
                          children: [
                        Text(p.name,
                            maxLines: 1,
                            overflow: TextOverflow.ellipsis,
                            style: const TextStyle(
                                color: Colors.white,
                                fontSize: 12,
                                fontWeight: FontWeight.bold)),
                        const SizedBox(height: 4),
                        Text("\$${p.sellPrice.toInt()}",
                            style: const TextStyle(
                                color: Color(0xFF4FC3F7),
                                fontSize: 13,
                                fontWeight: FontWeight.w700)),
                        if (p.stock < 5)
                          Text("⚠️ ${p.stock}",
                              style: const TextStyle(
                                  color: Colors.orange, fontSize: 11)),
                      ])),
                ]),
              ),
            );
          },
        ),
      ),
    ]);
  }

  // ══════════════════════════════════════════════════════════════════════════
  // 📦 Inventory List
  // ══════════════════════════════════════════════════════════════════════════
  Widget _buildInventoryList() {
    return _gradientBg(
      child: Scaffold(
        backgroundColor: Colors.transparent,
        appBar: _buildGlassAppBar(AppStrings.t("manageWarehouse")),
        floatingActionButton: _buildFAB(),
        body: inventory.isEmpty
            ? Center(
                child: Column(
                    mainAxisAlignment: MainAxisAlignment.center,
                    children: [
                    Icon(Icons.inventory_2_outlined,
                        size: 64, color: Colors.white.withOpacity(0.3)),
                    const SizedBox(height: 16),
                    Text(AppStrings.t("noOps"),
                        style: TextStyle(
                            color: Colors.white.withOpacity(0.5),
                            fontSize: 16)),
                  ]))
            : ListView.separated(
                padding: const EdgeInsets.all(20),
                itemCount: inventory.length,
                separatorBuilder: (_, __) => const SizedBox(height: 10),
                itemBuilder: (context, i) => _AnimatedEntrance(
                  delay: i * 60,
                  child: _buildProductTile(inventory[i], i),
                ),
              ),
      ),
    );
  }

  Widget _buildFAB() => TweenAnimationBuilder<double>(
        tween: Tween(begin: 0, end: 1),
        duration: const Duration(milliseconds: 600),
        curve: Curves.elasticOut,
        builder: (_, v, __) => Transform.scale(
          scale: v,
          child: FloatingActionButton.extended(
            onPressed: _showAddProductDialog,
            backgroundColor: const Color(0xFF4FC3F7),
            foregroundColor: Colors.white,
            icon: const Icon(Icons.add_rounded),
            label: Text(AppStrings.t("add")),
            elevation: 8,
          ),
        ),
      );

  Widget _buildProductTile(Product p, int i) {
    return Dismissible(
      key: Key(p.id + i.toString()),
      direction: DismissDirection.horizontal,
      background: Container(
        alignment: Alignment.centerLeft,
        padding: const EdgeInsets.symmetric(horizontal: 24),
        decoration: BoxDecoration(
            color: Colors.green.shade700,
            borderRadius: BorderRadius.circular(16)),
        child: const Icon(Icons.edit_rounded, color: Colors.white, size: 28),
      ),
      secondaryBackground: Container(
        alignment: Alignment.centerRight,
        padding: const EdgeInsets.symmetric(horizontal: 24),
        decoration: BoxDecoration(
            color: Colors.red.shade700,
            borderRadius: BorderRadius.circular(16)),
        child: const Icon(Icons.delete_rounded, color: Colors.white, size: 28),
      ),
      confirmDismiss: (dir) async {
        if (dir == DismissDirection.startToEnd) {
          _showEditProductDialog(p);
          return false;
        }
        return await _showDeleteConfirmation(p);
      },
      child: GestureDetector(
        onTap: () => _showProductDetails(p),
        onDoubleTap: () => _showTradeDialog(p),
        child: Container(
          padding: const EdgeInsets.all(14),
          decoration: BoxDecoration(
            color: Colors.white.withOpacity(0.07),
            borderRadius: BorderRadius.circular(16),
            border: Border.all(
                color: p.stock < 5
                    ? Colors.orange.withOpacity(0.4)
                    : Colors.white.withOpacity(0.08)),
          ),
          child: Row(children: [
            ClipRRect(
                borderRadius: BorderRadius.circular(10),
                child:
                    SafeNetworkImage(url: p.imageUrl, width: 52, height: 52)),
            const SizedBox(width: 14),
            Expanded(
                child: Column(
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: [
                  Text(p.name,
                      style: const TextStyle(
                          color: Colors.white,
                          fontWeight: FontWeight.bold,
                          fontSize: 15)),
                  const SizedBox(height: 4),
                  Row(children: [
                    Icon(Icons.layers_rounded,
                        size: 13, color: Colors.white.withOpacity(0.5)),
                    const SizedBox(width: 4),
                    Text("${AppStrings.t("quantity")}: ${p.stock}",
                        style: TextStyle(
                            color: Colors.white.withOpacity(0.6),
                            fontSize: 12)),
                    if (p.stock < 5) ...[
                      const SizedBox(width: 8),
                      Container(
                          padding: const EdgeInsets.symmetric(
                              horizontal: 6, vertical: 2),
                          decoration: BoxDecoration(
                              color: Colors.orange.withOpacity(0.2),
                              borderRadius: BorderRadius.circular(6)),
                          child:
                              const Text("⚠️", style: TextStyle(fontSize: 11)))
                    ],
                  ]),
                ])),
            Column(crossAxisAlignment: CrossAxisAlignment.end, children: [
              Text("\$${p.sellPrice.toInt()}",
                  style: const TextStyle(
                      color: Color(0xFF4FC3F7),
                      fontWeight: FontWeight.bold,
                      fontSize: 16)),
              const SizedBox(height: 4),
              Text("buy: \$${p.buyPrice.toInt()}",
                  style: TextStyle(
                      color: Colors.white.withOpacity(0.4), fontSize: 11)),
            ]),
          ]),
        ),
      ),
    );
  }

  // ══════════════════════════════════════════════════════════════════════════
  // 📊 Reports
  // ══════════════════════════════════════════════════════════════════════════
  Widget _buildReports() {
    final totalBuy = inventory.fold(0.0, (s, p) => s + p.stock * p.buyPrice);
    final totalSell = inventory.fold(0.0, (s, p) => s + p.stock * p.sellPrice);
    final profit = totalSell - totalBuy;
    final loss = totalBuy * 0.15;
    final totalUnits = inventory.fold(0, (s, p) => s + p.stock);
    final lowItems = inventory.where((p) => p.stock < 5).toList();
    final sorted = [
      ...inventory
    ]..sort((a, b) => (b.stock * b.sellPrice).compareTo(a.stock * a.sellPrice));

    return _gradientBg(
      child: Scaffold(
        backgroundColor: Colors.transparent,
        appBar: _buildGlassAppBar(AppStrings.t("reportsTitle")),
        body: SingleChildScrollView(
          padding: const EdgeInsets.all(16),
          child:
              Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
            // Summary cards
            _AnimatedEntrance(
                delay: 0,
                child: _buildReportSummary(
                    totalBuy, totalSell, profit, totalUnits)),
            const SizedBox(height: 20),
            // Finance sections
            _AnimatedEntrance(
                delay: 100,
                child: _ExpandableFinanceSection(
                    title: AppStrings.t("expectedProfit"),
                    icon: Icons.trending_up_rounded,
                    color: Colors.greenAccent,
                    value: profit,
                    total: totalSell,
                    details: [
                      _FinanceDetail(
                          label: AppStrings.t("revenueValue"),
                          value: "\$${totalSell.toInt()}",
                          color: Colors.tealAccent),
                      _FinanceDetail(
                          label: AppStrings.t("costValue"),
                          value: "\$${totalBuy.toInt()}",
                          color: const Color(0xFF4FC3F7)),
                      _FinanceDetail(
                          label: AppStrings.t("profitMargin"),
                          value: totalSell > 0
                              ? "${(profit / totalSell * 100).toStringAsFixed(1)}%"
                              : "0%",
                          color: Colors.greenAccent),
                      ...sorted.map((p) => _FinanceDetail(
                          label: p.name,
                          value:
                              "\$${(p.stock * (p.sellPrice - p.buyPrice)).toInt()}",
                          color: Colors.green.shade300)),
                    ])),
            const SizedBox(height: 12),
            _AnimatedEntrance(
                delay: 150,
                child: _ExpandableFinanceSection(
                    title: AppStrings.t("losses"),
                    icon: Icons.trending_down_rounded,
                    color: Colors.redAccent,
                    value: loss,
                    total: totalBuy,
                    details: [
                      _FinanceDetail(
                          label: AppStrings.t("costValue"),
                          value: "\$${totalBuy.toInt()}",
                          color: const Color(0xFF4FC3F7)),
                      _FinanceDetail(
                          label: AppStrings.t("lossRisk"),
                          value: "15%",
                          color: Colors.orange),
                      _FinanceDetail(
                          label: AppStrings.t("losses"),
                          value: "\$${loss.toInt()}",
                          color: Colors.redAccent),
                      ...lowItems.map((p) => _FinanceDetail(
                          label: p.name,
                          value: "${p.stock} ${AppStrings.t("pieces")}",
                          color: Colors.red.shade300)),
                    ])),
            const SizedBox(height: 20),
            // Per product
            _AnimatedEntrance(
                delay: 200, child: _SectionLabel(AppStrings.t("perProduct"))),
            const SizedBox(height: 10),
            ...sorted.asMap().entries.map((e) => _AnimatedEntrance(
                delay: 250 + e.key * 50,
                child: _buildProductReportCard(e.value, totalBuy))),
            // Low stock
            if (lowItems.isNotEmpty) ...[
              const SizedBox(height: 20),
              _AnimatedEntrance(
                  delay: 300,
                  child: _SectionLabel(AppStrings.t("lowStockWarnings"))),
              const SizedBox(height: 10),
              ...lowItems.map((p) =>
                  _AnimatedEntrance(delay: 350, child: _buildLowStockRow(p))),
            ],
            // Logs
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 400, child: _SectionLabel(AppStrings.t("lastOps"))),
            const SizedBox(height: 10),
            _AnimatedEntrance(delay: 420, child: _buildLogsSection()),
            // Download
            const SizedBox(height: 20),
            _AnimatedEntrance(delay: 450, child: _buildDownloadButton()),
            const SizedBox(height: 30),
          ]),
        ),
      ),
    );
  }

  Widget _buildReportSummary(
      double totalBuy, double totalSell, double profit, int totalUnits) {
    return GridView.count(
      crossAxisCount: 2,
      shrinkWrap: true,
      physics: const NeverScrollableScrollPhysics(),
      crossAxisSpacing: 10,
      mainAxisSpacing: 10,
      childAspectRatio: 1.5,
      children: [
        _ReportMiniCard(
            label: AppStrings.t("inventoryBuy"),
            value: "\$${totalBuy.toInt()}",
            icon: Icons.warehouse_outlined,
            color: const Color(0xFF4FC3F7)),
        _ReportMiniCard(
            label: AppStrings.t("inventorySell"),
            value: "\$${totalSell.toInt()}",
            icon: Icons.sell_outlined,
            color: Colors.tealAccent),
        _ReportMiniCard(
            label: AppStrings.t("expectedProfit"),
            value: "\$${profit.toInt()}",
            icon: Icons.trending_up_rounded,
            color: Colors.greenAccent),
        _ReportMiniCard(
            label: AppStrings.t("totalPiecesLabel"),
            value: "$totalUnits",
            icon: Icons.inventory_2_outlined,
            color: const Color(0xFFCE93D8)),
      ],
    );
  }

  Widget _buildProductReportCard(Product p, double totalBuy) {
    final itemValue = p.stock * p.buyPrice;
    final itemProfit = p.stock * (p.sellPrice - p.buyPrice);
    final percent = totalBuy > 0 ? (itemValue / totalBuy).clamp(0.0, 1.0) : 0.0;
    return Container(
      margin: const EdgeInsets.only(bottom: 10),
      padding: const EdgeInsets.all(14),
      decoration: BoxDecoration(
        color: Colors.white.withOpacity(0.06),
        borderRadius: BorderRadius.circular(14),
        border: Border.all(color: Colors.white.withOpacity(0.08)),
      ),
      child: Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
        Row(children: [
          ClipRRect(
              borderRadius: BorderRadius.circular(8),
              child: SafeNetworkImage(url: p.imageUrl, width: 36, height: 36)),
          const SizedBox(width: 10),
          Expanded(
              child: Text(p.name,
                  style: const TextStyle(
                      fontWeight: FontWeight.bold,
                      fontSize: 14,
                      color: Colors.white))),
          Text("\$${itemValue.toInt()}",
              style: const TextStyle(
                  color: Color(0xFF4FC3F7), fontWeight: FontWeight.bold)),
        ]),
        const SizedBox(height: 10),
        ClipRRect(
          borderRadius: BorderRadius.circular(6),
          child: TweenAnimationBuilder<double>(
            tween: Tween(begin: 0, end: percent),
            duration: const Duration(milliseconds: 800),
            curve: Curves.easeOut,
            builder: (_, v, __) => LinearProgressIndicator(
              value: v,
              minHeight: 6,
              backgroundColor: Colors.white.withOpacity(0.1),
              valueColor: const AlwaysStoppedAnimation(Color(0xFF4FC3F7)),
            ),
          ),
        ),
        const SizedBox(height: 8),
        Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
          Text("${p.stock} ${AppStrings.t("pieces")}",
              style: TextStyle(
                  color: Colors.white.withOpacity(0.5), fontSize: 11)),
          Text("profit: \$${itemProfit.toInt()}",
              style: const TextStyle(
                  color: Colors.greenAccent,
                  fontSize: 11,
                  fontWeight: FontWeight.w600)),
          Text("${(percent * 100).toStringAsFixed(1)}%",
              style: TextStyle(
                  color: Colors.white.withOpacity(0.5), fontSize: 11)),
        ]),
      ]),
    );
  }

  Widget _buildLowStockRow(Product p) => Container(
        margin: const EdgeInsets.only(bottom: 8),
        padding: const EdgeInsets.symmetric(horizontal: 14, vertical: 10),
        decoration: BoxDecoration(
          color: Colors.red.withOpacity(0.1),
          borderRadius: BorderRadius.circular(12),
          border: Border.all(color: Colors.red.withOpacity(0.3)),
        ),
        child: Row(children: [
          const Icon(Icons.warning_amber_rounded,
              color: Colors.orange, size: 20),
          const SizedBox(width: 10),
          Expanded(
              child: Text(p.name,
                  style: const TextStyle(
                      color: Colors.white, fontWeight: FontWeight.w600))),
          Container(
            padding: const EdgeInsets.symmetric(horizontal: 10, vertical: 4),
            decoration: BoxDecoration(
                color: Colors.red.shade800,
                borderRadius: BorderRadius.circular(8)),
            child: Text("${p.stock} ${AppStrings.t("pieces")}",
                style: const TextStyle(
                    color: Colors.white,
                    fontSize: 12,
                    fontWeight: FontWeight.bold)),
          ),
        ]),
      );

  Widget _buildLogsSection() {
    if (widget.logs.isEmpty)
      return Container(
        padding: const EdgeInsets.all(20),
        decoration: BoxDecoration(
            color: Colors.white.withOpacity(0.05),
            borderRadius: BorderRadius.circular(12)),
        child: Center(
            child: Text(AppStrings.t("noOps"),
                style: TextStyle(color: Colors.white.withOpacity(0.4)))),
      );
    return Column(
      children: widget.logs
          .take(8)
          .map((log) => Container(
                margin: const EdgeInsets.only(bottom: 6),
                padding:
                    const EdgeInsets.symmetric(horizontal: 12, vertical: 10),
                decoration: BoxDecoration(
                  color: (log['color'] as Color).withOpacity(0.08),
                  borderRadius: BorderRadius.circular(10),
                  border: Border.all(
                      color: (log['color'] as Color).withOpacity(0.2)),
                ),
                child: Row(children: [
                  Icon(log['icon'] as IconData,
                      color: log['color'] as Color, size: 18),
                  const SizedBox(width: 10),
                  Expanded(
                      child: Text(log['msg'] as String,
                          style: const TextStyle(
                              fontSize: 13, color: Colors.white))),
                  Text(log['time'] as String,
                      style: TextStyle(
                          color: Colors.white.withOpacity(0.4), fontSize: 11)),
                ]),
              ))
          .toList(),
    );
  }

  Widget _buildDownloadButton() {
    return StatefulBuilder(builder: (ctx, set) {
      bool downloaded = false;
      String? savedPath;
      return AnimatedContainer(
        duration: const Duration(milliseconds: 400),
        decoration: BoxDecoration(
          gradient: LinearGradient(
              colors: downloaded
                  ? [Colors.green.shade700, Colors.green.shade900]
                  : [const Color(0xFF1565C0), const Color(0xFF0288D1)]),
          borderRadius: BorderRadius.circular(16),
          boxShadow: [
            BoxShadow(
                color: (downloaded ? Colors.green : const Color(0xFF0288D1))
                    .withOpacity(0.4),
                blurRadius: 20)
          ],
        ),
        child: Material(
          color: Colors.transparent,
          child: InkWell(
            borderRadius: BorderRadius.circular(16),
            onTap: downloaded
                ? null
                : () async {
                    final path = await exportToExcel();
                    set(() {
                      downloaded = true;
                      savedPath = path;
                    });
                    if (mounted) {
                      ScaffoldMessenger.of(context).showSnackBar(SnackBar(
                        content: Row(children: [
                          const Icon(Icons.check_circle, color: Colors.white),
                          const SizedBox(width: 10),
                          Expanded(
                              child: Text(path != null
                                  ? "✅ ${AppStrings.t("reportDownloaded")}\n$path"
                                  : "❌ فشل التنزيل")),
                        ]),
                        backgroundColor:
                            path != null ? Colors.green.shade700 : Colors.red,
                        behavior: SnackBarBehavior.floating,
                        duration: const Duration(seconds: 5),
                        shape: RoundedRectangleBorder(
                            borderRadius: BorderRadius.circular(12)),
                      ));
                    }
                    await Future.delayed(const Duration(seconds: 4));
                    set(() {
                      downloaded = false;
                      savedPath = null;
                    });
                  },
            child: Padding(
              padding: const EdgeInsets.all(16),
              child: Row(children: [
                Icon(
                    downloaded
                        ? Icons.check_circle_outline
                        : Icons.download_rounded,
                    color: Colors.white,
                    size: 28),
                const SizedBox(width: 14),
                Expanded(
                    child: Column(
                        crossAxisAlignment: CrossAxisAlignment.start,
                        children: [
                      Text(AppStrings.t("downloadReport"),
                          style: const TextStyle(
                              color: Colors.white,
                              fontWeight: FontWeight.bold,
                              fontSize: 15)),
                      const SizedBox(height: 2),
                      Text(
                          downloaded && savedPath != null
                              ? savedPath!
                              : AppStrings.t("downloadReportSub"),
                          style: TextStyle(
                              color: Colors.white.withOpacity(0.7),
                              fontSize: 11),
                          maxLines: 2,
                          overflow: TextOverflow.ellipsis),
                    ])),
                if (!downloaded)
                  Container(
                    padding:
                        const EdgeInsets.symmetric(horizontal: 16, vertical: 8),
                    decoration: BoxDecoration(
                        color: Colors.white.withOpacity(0.2),
                        borderRadius: BorderRadius.circular(10)),
                    child: const Icon(Icons.download_rounded,
                        color: Colors.white, size: 20),
                  ),
              ]),
            ),
          ),
        ),
      );
    });
  }

  // ══════════════════════════════════════════════════════════════════════════
  // ⚙️ Settings
  // ══════════════════════════════════════════════════════════════════════════
  Widget _buildSettings() {
    return _gradientBg(
      child: Scaffold(
        backgroundColor: Colors.transparent,
        appBar: _buildGlassAppBar(AppStrings.t("settingsTitle")),
        body: ListView(
          padding: const EdgeInsets.all(16),
          children: [
            _AnimatedEntrance(
                delay: 0, child: _SectionLabel(AppStrings.t("appearance"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 50,
                child: _GlassCard(children: [
                  _GlassSwitch(
                      icon: Icons.dark_mode_outlined,
                      iconColor: Colors.indigo.shade300,
                      title: AppStrings.t("darkMode"),
                      subtitle: AppStrings.t("darkModeSub"),
                      value: widget.isDark,
                      onChanged: widget.onThemeChanged),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 100,
                child: _SectionLabel(AppStrings.t("notifications"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 120,
                child: _GlassCard(children: [
                  _GlassSwitch(
                      icon: _notificationsEnabled
                          ? Icons.notifications_active_outlined
                          : Icons.notifications_off_outlined,
                      iconColor:
                          _notificationsEnabled ? Colors.orange : Colors.grey,
                      title: AppStrings.t("enableNotifications"),
                      subtitle: AppStrings.t("enableNotificationsSub"),
                      value: _notificationsEnabled,
                      onChanged: (v) async {
                        setState(() => _notificationsEnabled = v);
                        await DatabaseHelper.setSetting('notifications', v.toString());
                      }),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 150, child: _SectionLabel(AppStrings.t("language"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 170,
                child: _GlassCard(children: [
                  _GlassTile(
                      icon: Icons.language_rounded,
                      iconColor: const Color(0xFF4FC3F7),
                      title: AppStrings.t("chooseLanguage"),
                      subtitle: widget.currentLang == "ar"
                          ? AppStrings.t("arabic")
                          : widget.currentLang == "fr"
                              ? AppStrings.t("french")
                              : AppStrings.t("english"),
                      onTap: _showLanguageDialog),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 200, child: _SectionLabel(AppStrings.t("account"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 220,
                child: _GlassCard(children: [
                  _GlassTile(
                      icon: Icons.person_outline,
                      iconColor: const Color(0xFF4FC3F7),
                      title: AppStrings.t("editAccount"),
                      subtitle: widget.adminUser,
                      onTap: _showProfileEditDialog),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.lock_outline,
                      iconColor: const Color(0xFF4FC3F7),
                      title: AppStrings.t("changePassword"),
                      subtitle: AppStrings.t("updateLogin"),
                      onTap: _showProfileEditDialog),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.logout_rounded,
                      iconColor: Colors.redAccent,
                      title: AppStrings.t("logout"),
                      titleColor: Colors.redAccent,
                      onTap: () => showDialog(
                          context: context,
                          builder: (c) => _buildLogoutDialog(c))),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 260,
                child: _SectionLabel(AppStrings.t("warehouseSection"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 280,
                child: _GlassCard(children: [
                  _GlassTile(
                      icon: Icons.inventory_2_outlined,
                      iconColor: Colors.tealAccent,
                      title: AppStrings.t("currentProducts"),
                      trailing: Text("${inventory.length}",
                          style: const TextStyle(
                              color: Colors.tealAccent,
                              fontWeight: FontWeight.bold,
                              fontSize: 18))),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.warning_amber_outlined,
                      iconColor: Colors.orange,
                      title: AppStrings.t("lowStockProducts"),
                      trailing: Text(
                          "${inventory.where((p) => p.stock < 5).length}",
                          style: const TextStyle(
                              color: Colors.orange,
                              fontWeight: FontWeight.bold,
                              fontSize: 18))),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.delete_sweep_outlined,
                      iconColor: Colors.redAccent,
                      title: AppStrings.t("clearAll"),
                      titleColor: Colors.redAccent,
                      subtitle: AppStrings.t("clearAllSub"),
                      onTap: () => showDialog(
                          context: context,
                          builder: (c) => _buildClearAllDialog(c))),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 320, child: _SectionLabel(AppStrings.t("logsSection"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 340,
                child: _GlassCard(children: [
                  _GlassTile(
                      icon: Icons.history_rounded,
                      iconColor: const Color(0xFFCE93D8),
                      title: AppStrings.t("logsCount"),
                      trailing: Text("${widget.logs.length}",
                          style: const TextStyle(
                              color: Color(0xFFCE93D8),
                              fontWeight: FontWeight.bold,
                              fontSize: 18))),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.clear_all_rounded,
                      iconColor: Colors.redAccent,
                      title: AppStrings.t("clearLogs"),
                      titleColor: Colors.redAccent,
                      onTap: () => showDialog(
                          context: context,
                          builder: (c) => _buildClearLogsDialog(c))),
                ])),
            const SizedBox(height: 20),
            _AnimatedEntrance(
                delay: 380, child: _SectionLabel(AppStrings.t("about"))),
            const SizedBox(height: 8),
            _AnimatedEntrance(
                delay: 400,
                child: _GlassCard(children: [
                  _GlassTile(
                      icon: Icons.info_outline,
                      iconColor: Colors.white54,
                      title: AppStrings.t("version"),
                      trailing: const Text("1.0.0",
                          style: TextStyle(color: Colors.white54))),
                  _GlassDivider(),
                  _GlassTile(
                      icon: Icons.code_rounded,
                      iconColor: Colors.white54,
                      title: AppStrings.t("builtWith"),
                      trailing: const Text("Flutter & Material 3",
                          style:
                              TextStyle(color: Colors.white54, fontSize: 12))),
                ])),
            const SizedBox(height: 30),
          ],
        ),
      ),
    );
  }

  // ── Glass AppBar ───────────────────────────────────────────────────────────
  PreferredSizeWidget _buildGlassAppBar(String title) => AppBar(
        backgroundColor: Colors.transparent,
        flexibleSpace: Container(
          decoration: BoxDecoration(
            gradient: LinearGradient(
                colors: [Colors.white.withOpacity(0.05), Colors.transparent],
                begin: Alignment.topCenter,
                end: Alignment.bottomCenter),
            border: Border(
                bottom: BorderSide(color: Colors.white.withOpacity(0.08))),
          ),
        ),
        title: ShaderMask(
          shaderCallback: (b) =>
              const LinearGradient(colors: [Color(0xFF4FC3F7), Colors.white])
                  .createShader(b),
          child: Text(title,
              style: const TextStyle(
                  fontWeight: FontWeight.bold,
                  fontSize: 20,
                  color: Colors.white)),
        ),
        centerTitle: false,
      );

  // ── Dialogs ────────────────────────────────────────────────────────────────
  Widget _buildLogoutDialog(BuildContext c) => _GlassDialog(
        title: AppStrings.t("logout"),
        content: AppStrings.t("logoutConfirm"),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(c),
              child: Text(AppStrings.t("cancel"),
                  style: const TextStyle(color: Colors.white70))),
          TextButton(
              onPressed: () {
                Navigator.pop(c);
                widget.onLogout();
              },
              child: Text(AppStrings.t("logout"),
                  style: const TextStyle(
                      color: Colors.redAccent, fontWeight: FontWeight.bold))),
        ],
      );

  Widget _buildClearAllDialog(BuildContext c) => _GlassDialog(
        title: AppStrings.t("warning"),
        content: AppStrings.t("clearAllConfirm"),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(c),
              child: Text(AppStrings.t("cancel"),
                  style: const TextStyle(color: Colors.white70))),
          TextButton(
              onPressed: () async {
                setState(() => inventory.clear());
                await DatabaseHelper._clearAllProducts();
                widget.addLog(AppStrings.t("allCleared"), Icons.delete_forever,
                    Colors.red);
                Navigator.pop(c);
              },
              child: Text(AppStrings.t("deleteAll"),
                  style: const TextStyle(
                      color: Colors.redAccent, fontWeight: FontWeight.bold))),
        ],
      );

  Widget _buildClearLogsDialog(BuildContext c) => _GlassDialog(
        title: AppStrings.t("clearLogs"),
        content: AppStrings.t("clearLogsConfirm"),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(c),
              child: Text(AppStrings.t("cancel"),
                  style: const TextStyle(color: Colors.white70))),
          TextButton(
              onPressed: () async {
                setState(() => widget.logs.clear());
                await DatabaseHelper.clearLogs();
                Navigator.pop(c);
              },
              child: Text(AppStrings.t("clear"),
                  style: const TextStyle(
                      color: Colors.redAccent, fontWeight: FontWeight.bold))),
        ],
      );

  // ── Language ───────────────────────────────────────────────────────────────
  void _showLanguageDialog() {
    showDialog(
        context: context,
        builder: (c) => _GlassDialog(
              title: AppStrings.t("chooseLanguage"),
              contentWidget: Column(mainAxisSize: MainAxisSize.min, children: [
                _LangOption(
                    label: "🇸🇦  ${AppStrings.t("arabic")}",
                    lang: "ar",
                    current: widget.currentLang,
                    onTap: (l) {
                      widget.onLangChanged(l);
                      setState(() {});
                      Navigator.pop(c);
                    }),
                _LangOption(
                    label: "🇫🇷  ${AppStrings.t("french")}",
                    lang: "fr",
                    current: widget.currentLang,
                    onTap: (l) {
                      widget.onLangChanged(l);
                      setState(() {});
                      Navigator.pop(c);
                    }),
                _LangOption(
                    label: "🇬🇧  ${AppStrings.t("english")}",
                    lang: "en",
                    current: widget.currentLang,
                    onTap: (l) {
                      widget.onLangChanged(l);
                      setState(() {});
                      Navigator.pop(c);
                    }),
              ]),
              actions: [],
            ));
  }

  // ── Add product ────────────────────────────────────────────────────────────
  void _showAddProductDialog() {
    final nameC = TextEditingController(),
        idC = TextEditingController(),
        stockC = TextEditingController(),
        buyC = TextEditingController(),
        sellC = TextEditingController(),
        imgC = TextEditingController();
    showDialog(
        context: context,
        builder: (c) => _GlassDialog(
              title: AppStrings.t("addProduct"),
              contentWidget: SingleChildScrollView(
                  child: Column(mainAxisSize: MainAxisSize.min, children: [
                _GlassInput(
                    controller: nameC,
                    label: AppStrings.t("productName"),
                    icon: Icons.label_outline),
                const SizedBox(height: 10),
                _GlassInput(
                    controller: idC,
                    label: AppStrings.t("productCode"),
                    icon: Icons.qr_code_rounded),
                const SizedBox(height: 10),
                _GlassInput(
                    controller: imgC,
                    label: AppStrings.t("imageLink"),
                    icon: Icons.image_outlined),
                const SizedBox(height: 10),
                Row(children: [
                  Expanded(
                      child: _GlassInput(
                          controller: stockC,
                          label: AppStrings.t("quantity"),
                          icon: Icons.numbers,
                          numeric: true)),
                  const SizedBox(width: 10),
                  Expanded(
                      child: _GlassInput(
                          controller: buyC,
                          label: AppStrings.t("buyPrice"),
                          icon: Icons.arrow_downward,
                          numeric: true)),
                ]),
                const SizedBox(height: 10),
                _GlassInput(
                    controller: sellC,
                    label: AppStrings.t("sellPrice"),
                    icon: Icons.arrow_upward,
                    numeric: true),
              ])),
              actions: [
                TextButton(
                    onPressed: () => Navigator.pop(c),
                    child: Text(AppStrings.t("cancel"),
                        style: const TextStyle(color: Colors.white70))),
                FilledButton(
                  onPressed: () async {
                    if (nameC.text.isEmpty) return;
                    final product = Product(
                        id: idC.text,
                        name: nameC.text,
                        stock: int.tryParse(stockC.text) ?? 0,
                        buyPrice: double.tryParse(buyC.text) ?? 0,
                        sellPrice: double.tryParse(sellC.text) ?? 0,
                        imageUrl: imgC.text);
                    setState(() => inventory.add(product));
                    await DatabaseHelper.insertProduct(product);
                    widget.addLog(
                        "${AppStrings.t("addedProduct")} ${nameC.text}",
                        Icons.add_business_rounded,
                        Colors.blue);
                    Navigator.pop(c);
                  },
                  style: FilledButton.styleFrom(
                      backgroundColor: const Color(0xFF4FC3F7)),
                  child: Text(AppStrings.t("add")),
                ),
              ],
            ));
  }

  // ── Product details ────────────────────────────────────────────────────────
  void _showProductDetails(Product p) {
    showDialog(
        context: context,
        builder: (c) => _GlassDialog(
              title: p.name,
              contentWidget: Column(mainAxisSize: MainAxisSize.min, children: [
                ClipRRect(
                    borderRadius: BorderRadius.circular(12),
                    child: SafeNetworkImage(
                        url: p.imageUrl,
                        width: 260,
                        height: 140,
                        fit: BoxFit.contain,
                        iconSize: 60)),
                const SizedBox(height: 16),
                _DetailRow(AppStrings.t("productCode2"), p.id),
                _DetailRow(AppStrings.t("availableQty"),
                    "${p.stock} ${AppStrings.t("pieces")}"),
                _DetailRow(
                    AppStrings.t("buyPriceLabel"), "${p.buyPrice.toInt()} \$"),
                _DetailRow(AppStrings.t("sellPriceLabel"),
                    "${p.sellPrice.toInt()} \$"),
                _DetailRow(
                    "Profit/unit:", "\$${(p.sellPrice - p.buyPrice).toInt()}"),
              ]),
              actions: [
                TextButton(
                    onPressed: () => Navigator.pop(c),
                    child: Text(AppStrings.t("close"),
                        style: const TextStyle(color: Color(0xFF4FC3F7))))
              ],
            ));
  }

  // ── Edit product ───────────────────────────────────────────────────────────
  void _showEditProductDialog(Product p) {
    final nameC = TextEditingController(text: p.name),
        stockC = TextEditingController(text: p.stock.toString()),
        buyC = TextEditingController(text: p.buyPrice.toString()),
        sellC = TextEditingController(text: p.sellPrice.toString()),
        imgC = TextEditingController(text: p.imageUrl);
    showDialog(
        context: context,
        builder: (c) => _GlassDialog(
              title: "${AppStrings.t("edit")} ${p.name}",
              contentWidget: SingleChildScrollView(
                  child: Column(mainAxisSize: MainAxisSize.min, children: [
                _GlassInput(
                    controller: nameC,
                    label: AppStrings.t("name"),
                    icon: Icons.label_outline),
                const SizedBox(height: 10),
                _GlassInput(
                    controller: imgC,
                    label: AppStrings.t("imageLink"),
                    icon: Icons.image_outlined),
                const SizedBox(height: 10),
                _GlassInput(
                    controller: stockC,
                    label: AppStrings.t("stock"),
                    icon: Icons.numbers,
                    numeric: true),
                const SizedBox(height: 10),
                Row(children: [
                  Expanded(
                      child: _GlassInput(
                          controller: buyC,
                          label: AppStrings.t("buyPrice"),
                          icon: Icons.arrow_downward,
                          numeric: true)),
                  const SizedBox(width: 10),
                  Expanded(
                      child: _GlassInput(
                          controller: sellC,
                          label: AppStrings.t("sellPrice"),
                          icon: Icons.arrow_upward,
                          numeric: true)),
                ]),
              ])),
              actions: [
                TextButton(
                    onPressed: () => Navigator.pop(c),
                    child: Text(AppStrings.t("cancel"),
                        style: const TextStyle(color: Colors.white70))),
                FilledButton(
                  onPressed: () async {
                    setState(() {
                      p.name = nameC.text;
                      p.imageUrl = imgC.text;
                      p.stock = int.tryParse(stockC.text) ?? p.stock;
                      p.buyPrice = double.tryParse(buyC.text) ?? p.buyPrice;
                      p.sellPrice = double.tryParse(sellC.text) ?? p.sellPrice;
                    });
                    await DatabaseHelper.updateProduct(p);
                    widget.addLog(AppStrings.t("editedProduct"), Icons.edit,
                        Colors.green);
                    Navigator.pop(c);
                  },
                  style: FilledButton.styleFrom(
                      backgroundColor: const Color(0xFF4FC3F7)),
                  child: Text(AppStrings.t("save")),
                ),
              ],
            ));
  }

  // ── Search ─────────────────────────────────────────────────────────────────
  Widget _buildSearchSection() {
    final filtered = inventory
        .where((p) => p.name.toLowerCase().contains(searchQuery.toLowerCase()))
        .toList();
    return Column(children: [
      Container(
        decoration: BoxDecoration(
            color: Colors.white.withOpacity(0.1),
            borderRadius: BorderRadius.circular(14),
            border: Border.all(color: Colors.white.withOpacity(0.15))),
        child: TextField(
          focusNode: _searchFocusNode,
          style: const TextStyle(color: Colors.white),
          onChanged: (v) => setState(() => searchQuery = v),
          decoration: InputDecoration(
            hintText: AppStrings.t("search"),
            hintStyle: const TextStyle(color: Colors.white38),
            prefixIcon: const Icon(Icons.search_rounded, color: Colors.white54),
            suffixIcon: searchQuery.isNotEmpty
                ? IconButton(
                    icon: const Icon(Icons.clear, color: Colors.white54),
                    onPressed: () => setState(() => searchQuery = ""))
                : null,
            border: InputBorder.none,
            contentPadding: const EdgeInsets.symmetric(vertical: 16),
          ),
        ),
      ),
      AnimatedSwitcher(
        duration: const Duration(milliseconds: 300),
        child: searchQuery.isNotEmpty
            ? Container(
                key: const ValueKey("results"),
                margin: const EdgeInsets.only(top: 6),
                constraints: const BoxConstraints(maxHeight: 220),
                decoration: BoxDecoration(
                    color: const Color(0xFF111827),
                    borderRadius: BorderRadius.circular(14),
                    border: Border.all(color: Colors.white.withOpacity(0.1))),
                child: filtered.isEmpty
                    ? Padding(
                        padding: const EdgeInsets.all(20),
                        child: Center(
                            child: Text("No results",
                                style: TextStyle(
                                    color: Colors.white.withOpacity(0.4)))))
                    : ListView.builder(
                        shrinkWrap: true,
                        itemCount: filtered.length,
                        itemBuilder: (ctx, i) => ListTile(
                              leading: ClipRRect(
                                  borderRadius: BorderRadius.circular(8),
                                  child: SafeNetworkImage(
                                      url: filtered[i].imageUrl,
                                      width: 36,
                                      height: 36)),
                              title: Text(filtered[i].name,
                                  style: const TextStyle(color: Colors.white)),
                              subtitle: Text(
                                  "\$${filtered[i].sellPrice.toInt()}",
                                  style: const TextStyle(
                                      color: Color(0xFF4FC3F7))),
                              onTap: () {
                                _searchFocusNode.unfocus();
                                setState(() => searchQuery = "");
                                _showProductDetails(filtered[i]);
                              },
                            )),
              )
            : const SizedBox.shrink(),
      ),
    ]);
  }

  // ── Detail bottom sheet ────────────────────────────────────────────────────
  void _showDetailSheet(String type, String title, Color color) {
    List<Widget> items = [];
    if (type == "value") {
      items = inventory
          .map((p) => ListTile(
                leading: ClipRRect(
                    borderRadius: BorderRadius.circular(8),
                    child: SafeNetworkImage(
                        url: p.imageUrl, width: 36, height: 36)),
                title:
                    Text(p.name, style: const TextStyle(color: Colors.white)),
                subtitle: Text("${p.stock} × \$${p.buyPrice.toInt()}",
                    style: const TextStyle(color: Colors.white60)),
                trailing: Text("\$${(p.stock * p.buyPrice).toInt()}",
                    style: const TextStyle(
                        color: Color(0xFF4FC3F7), fontWeight: FontWeight.bold)),
              ))
          .toList();
    } else if (type == "low_stock") {
      items = inventory
          .where((p) => p.stock < 5)
          .map((p) => ListTile(
                leading: const Icon(Icons.warning_amber_rounded,
                    color: Colors.orange),
                title:
                    Text(p.name, style: const TextStyle(color: Colors.white)),
                trailing: Text("${p.stock} ${AppStrings.t("pieces")}",
                    style: const TextStyle(
                        color: Colors.orange, fontWeight: FontWeight.bold)),
              ))
          .toList();
    } else {
      items = inventory
          .map((p) => ListTile(
                leading: ClipRRect(
                    borderRadius: BorderRadius.circular(8),
                    child: SafeNetworkImage(
                        url: p.imageUrl, width: 36, height: 36)),
                title:
                    Text(p.name, style: const TextStyle(color: Colors.white)),
                subtitle: Text("${p.stock} ${AppStrings.t("pieces")}",
                    style: const TextStyle(color: Colors.white60)),
              ))
          .toList();
    }
    showModalBottomSheet(
        context: context,
        isScrollControlled: true,
        backgroundColor: Colors.transparent,
        builder: (ctx) => Container(
              height: MediaQuery.of(ctx).size.height * 0.6,
              decoration: BoxDecoration(
                gradient: LinearGradient(
                    colors: [const Color(0xFF0D1B2A), const Color(0xFF111827)],
                    begin: Alignment.topCenter,
                    end: Alignment.bottomCenter),
                borderRadius:
                    const BorderRadius.vertical(top: Radius.circular(24)),
                border: Border.all(color: Colors.white.withOpacity(0.1)),
              ),
              child: Column(children: [
                const SizedBox(height: 12),
                Container(
                    width: 40,
                    height: 4,
                    decoration: BoxDecoration(
                        color: Colors.white30,
                        borderRadius: BorderRadius.circular(10))),
                const SizedBox(height: 16),
                Text(title,
                    style: TextStyle(
                        fontSize: 18,
                        fontWeight: FontWeight.bold,
                        color: color)),
                const Divider(color: Colors.white12, height: 24),
                Expanded(child: ListView(children: items)),
              ]),
            ));
  }

  // ── Notifications ──────────────────────────────────────────────────────────
  void _showNotifications() {
    final List<Map<String, dynamic>> notifs = [];
    if (_notificationsEnabled) {
      for (var p in inventory.where((p) => p.stock < 5)) {
        notifs.add({
          "msg": "${AppStrings.t("lowStockItem")}: ${p.name}",
          "time": "Now",
          "icon": Icons.warning_amber_rounded,
          "color": Colors.orange
        });
      }
    }
    notifs.addAll(widget.logs);
    showModalBottomSheet(
        context: context,
        isScrollControlled: true,
        backgroundColor: Colors.transparent,
        builder: (ctx) => Container(
              height: MediaQuery.of(ctx).size.height * 0.7,
              decoration: BoxDecoration(
                gradient: const LinearGradient(
                    colors: [Color(0xFF0D1B2A), Color(0xFF111827)],
                    begin: Alignment.topCenter,
                    end: Alignment.bottomCenter),
                borderRadius:
                    const BorderRadius.vertical(top: Radius.circular(24)),
                border: Border.all(color: Colors.white.withOpacity(0.1)),
              ),
              child: Column(children: [
                const SizedBox(height: 12),
                Container(
                    width: 40,
                    height: 4,
                    decoration: BoxDecoration(
                        color: Colors.white30,
                        borderRadius: BorderRadius.circular(10))),
                const SizedBox(height: 16),
                Text(AppStrings.t("notifAlerts"),
                    style: const TextStyle(
                        fontSize: 18,
                        fontWeight: FontWeight.bold,
                        color: Colors.white)),
                const Divider(color: Colors.white12, height: 24),
                Expanded(
                    child: notifs.isEmpty
                        ? Center(
                            child: Text(AppStrings.t("noNotif"),
                                style: const TextStyle(color: Colors.white38)))
                        : ListView.builder(
                            itemCount: notifs.length,
                            itemBuilder: (ctx, i) => Container(
                                  margin: const EdgeInsets.symmetric(
                                      horizontal: 16, vertical: 4),
                                  padding: const EdgeInsets.symmetric(
                                      horizontal: 14, vertical: 10),
                                  decoration: BoxDecoration(
                                      color: (notifs[i]['color'] as Color)
                                          .withOpacity(0.08),
                                      borderRadius: BorderRadius.circular(12),
                                      border: Border.all(
                                          color: (notifs[i]['color'] as Color)
                                              .withOpacity(0.2))),
                                  child: Row(children: [
                                    Icon(notifs[i]['icon'] as IconData,
                                        color: notifs[i]['color'] as Color,
                                        size: 20),
                                    const SizedBox(width: 10),
                                    Expanded(
                                        child: Text(notifs[i]['msg'] as String,
                                            style: const TextStyle(
                                                color: Colors.white,
                                                fontSize: 13))),
                                    Text(notifs[i]['time'] as String,
                                        style: const TextStyle(
                                            color: Colors.white38,
                                            fontSize: 11)),
                                  ]),
                                ))),
              ]),
            ));
  }

  // ── Profile edit ───────────────────────────────────────────────────────────
  void _showProfileEditDialog() {
    final userC = TextEditingController(text: widget.adminUser);
    final passC = TextEditingController(text: widget.adminPass);
    bool obs = true;
    showDialog(
        context: context,
        builder: (ctx) => StatefulBuilder(
            builder: (ctx, set) => _GlassDialog(
                  title: AppStrings.t("editAccount"),
                  contentWidget:
                      Column(mainAxisSize: MainAxisSize.min, children: [
                    _GlassInput(
                        controller: userC,
                        label: AppStrings.t("username"),
                        icon: Icons.person_outline),
                    const SizedBox(height: 10),
                    _GlassInput(
                        controller: passC,
                        label: AppStrings.t("password"),
                        icon: Icons.lock_outline,
                        obscure: obs,
                        suffixIcon: IconButton(
                            icon: Icon(
                                obs ? Icons.visibility_off : Icons.visibility,
                                color: Colors.white54),
                            onPressed: () => set(() => obs = !obs))),
                  ]),
                  actions: [
                    TextButton(
                        onPressed: widget.onLogout,
                        child: Text(AppStrings.t("logout"),
                            style: const TextStyle(color: Colors.redAccent))),
                    TextButton(
                        onPressed: () => Navigator.pop(ctx),
                        child: Text(AppStrings.t("cancel"),
                            style: const TextStyle(color: Colors.white70))),
                    FilledButton(
                        onPressed: () {
                          widget.onProfileUpdate(userC.text, passC.text);
                          Navigator.pop(ctx);
                        },
                        style: FilledButton.styleFrom(
                            backgroundColor: const Color(0xFF4FC3F7)),
                        child: Text(AppStrings.t("save"))),
                  ],
                )));
  }

  // ── Trade dialog ───────────────────────────────────────────────────────────
  void _showTradeDialog(Product p) {
    String type = AppStrings.t("sell");
    final qtyC = TextEditingController(text: "1");
    showDialog(
        context: context,
        builder: (c) => StatefulBuilder(
            builder: (ctx, set) => _GlassDialog(
                  title: "${AppStrings.t("sellBuy")}: ${p.name}",
                  contentWidget:
                      Column(mainAxisSize: MainAxisSize.min, children: [
                    Row(
                        mainAxisAlignment: MainAxisAlignment.spaceAround,
                        children: [
                          ChoiceChip(
                              label: Text(AppStrings.t("sell")),
                              selected: type == AppStrings.t("sell"),
                              onSelected: (_) =>
                                  set(() => type = AppStrings.t("sell")),
                              selectedColor: Colors.redAccent.withOpacity(0.3),
                              labelStyle: TextStyle(
                                  color: type == AppStrings.t("sell")
                                      ? Colors.redAccent
                                      : Colors.white70)),
                          ChoiceChip(
                              label: Text(AppStrings.t("buy")),
                              selected: type == AppStrings.t("buy"),
                              onSelected: (_) =>
                                  set(() => type = AppStrings.t("buy")),
                              selectedColor:
                                  Colors.greenAccent.withOpacity(0.3),
                              labelStyle: TextStyle(
                                  color: type == AppStrings.t("buy")
                                      ? Colors.greenAccent
                                      : Colors.white70)),
                        ]),
                    const SizedBox(height: 16),
                    _GlassInput(
                        controller: qtyC,
                        label: AppStrings.t("quantity"),
                        icon: Icons.numbers,
                        numeric: true),
                  ]),
                  actions: [
                    TextButton(
                        onPressed: () => Navigator.pop(c),
                        child: Text(AppStrings.t("cancel"),
                            style: const TextStyle(color: Colors.white70))),
                    FilledButton(
                      onPressed: () async {
                        final qty = int.tryParse(qtyC.text) ?? 0;
                        setState(() {
                          if (type == AppStrings.t("sell")) {
                            if (p.stock >= qty) {
                              p.stock -= qty;
                              widget.addLog(
                                  "${AppStrings.t("soldQty")} $qty ${AppStrings.t("from")} ${p.name}",
                                  Icons.trending_down,
                                  Colors.red);
                            } else {
                              ScaffoldMessenger.of(context).showSnackBar(
                                  SnackBar(
                                      content: Text(AppStrings.t("stockLow")),
                                      backgroundColor: Colors.red));
                              return;
                            }
                          } else {
                            p.stock += qty;
                            widget.addLog(
                                "${AppStrings.t("boughtQty")} $qty ${AppStrings.t("from")} ${p.name}",
                                Icons.trending_up,
                                Colors.green);
                          }
                        });
                        await DatabaseHelper.updateProductStock(p.id, p.stock);
                        Navigator.pop(c);
                      },
                      style: FilledButton.styleFrom(
                          backgroundColor: const Color(0xFF4FC3F7)),
                      child: Text(AppStrings.t("execute")),
                    ),
                  ],
                )));
  }

  // ── Delete confirm ─────────────────────────────────────────────────────────
  Future<bool> _showDeleteConfirmation(Product p) async {
    return await showDialog(
            context: context,
            builder: (c) => _GlassDialog(
                  title: AppStrings.t("confirmDelete"),
                  content: "${AppStrings.t("confirmDeleteMsg")} ${p.name}؟",
                  actions: [
                    TextButton(
                        onPressed: () => Navigator.pop(c, false),
                        child: Text(AppStrings.t("cancel"),
                            style: const TextStyle(color: Colors.white70))),
                    TextButton(
                        onPressed: () async {
                          setState(() => inventory.remove(p));
                          await DatabaseHelper.deleteProduct(p.id);
                          widget.addLog(
                              "${AppStrings.t("deletedProduct")} ${p.name}",
                              Icons.delete,
                              Colors.red);
                          Navigator.pop(c, true);
                        },
                        child: Text(AppStrings.t("delete"),
                            style: const TextStyle(
                                color: Colors.redAccent,
                                fontWeight: FontWeight.bold))),
                  ],
                )) ??
        false;
  }
}

// ══════════════════════════════════════════════════════════════════════════════
// 🎨 Reusable Animated Widgets
// ══════════════════════════════════════════════════════════════════════════════

/// Animated entrance — slide + fade in with delay
class _AnimatedEntrance extends StatefulWidget {
  final Widget child;
  final int delay;
  const _AnimatedEntrance({required this.child, this.delay = 0});
  @override
  State<_AnimatedEntrance> createState() => _AnimatedEntranceState();
}

class _AnimatedEntranceState extends State<_AnimatedEntrance>
    with SingleTickerProviderStateMixin {
  late AnimationController _c;
  late Animation<double> _fade, _slide;

  @override
  void initState() {
    super.initState();
    _c = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 500));
    _fade = CurvedAnimation(parent: _c, curve: Curves.easeOut);
    _slide = Tween<double>(begin: 30, end: 0)
        .animate(CurvedAnimation(parent: _c, curve: Curves.easeOutCubic));
    Future.delayed(Duration(milliseconds: widget.delay), () {
      if (mounted) _c.forward();
    });
  }

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) => AnimatedBuilder(
        animation: _c,
        builder: (_, __) => Opacity(
            opacity: _fade.value,
            child: Transform.translate(
                offset: Offset(0, _slide.value), child: widget.child)),
      );
}

/// Stat card for dashboard
class _StatCard extends StatefulWidget {
  final String title, value;
  final IconData icon;
  final Color color;
  final VoidCallback onTap;
  const _StatCard(
      {required this.title,
      required this.value,
      required this.icon,
      required this.color,
      required this.onTap});
  @override
  State<_StatCard> createState() => _StatCardState();
}

class _StatCardState extends State<_StatCard>
    with SingleTickerProviderStateMixin {
  late AnimationController _c;
  late Animation<double> _scale;

  @override
  void initState() {
    super.initState();
    _c = AnimationController(
        vsync: this,
        duration: const Duration(milliseconds: 150),
        lowerBound: 0.95,
        upperBound: 1.0)
      ..value = 1.0;
    _scale = _c;
  }

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) => GestureDetector(
        onTapDown: (_) => _c.reverse(),
        onTapUp: (_) {
          _c.forward();
          widget.onTap();
        },
        onTapCancel: () => _c.forward(),
        child: AnimatedBuilder(
          animation: _scale,
          builder: (_, child) =>
              Transform.scale(scale: _scale.value, child: child),
          child: Container(
            padding: const EdgeInsets.all(16),
            decoration: BoxDecoration(
              color: Colors.white.withOpacity(0.07),
              borderRadius: BorderRadius.circular(18),
              border: Border.all(color: widget.color.withOpacity(0.25)),
              boxShadow: [
                BoxShadow(color: widget.color.withOpacity(0.1), blurRadius: 12)
              ],
            ),
            child:
                Column(crossAxisAlignment: CrossAxisAlignment.start, children: [
              Container(
                padding: const EdgeInsets.all(8),
                decoration: BoxDecoration(
                    color: widget.color.withOpacity(0.15),
                    borderRadius: BorderRadius.circular(10)),
                child: Icon(widget.icon, color: widget.color, size: 20),
              ),
              const SizedBox(height: 12),
              Text(widget.value,
                  style: const TextStyle(
                      color: Colors.white,
                      fontSize: 20,
                      fontWeight: FontWeight.w800)),
              const SizedBox(height: 4),
              Text(widget.title,
                  style: TextStyle(
                      color: Colors.white.withOpacity(0.55), fontSize: 12),
                  maxLines: 1,
                  overflow: TextOverflow.ellipsis),
            ]),
          ),
        ),
      );
}

/// Glass button with badge
class _GlassButton extends StatelessWidget {
  final IconData icon;
  final int badge;
  final VoidCallback onTap;
  const _GlassButton({required this.icon, required this.onTap, this.badge = 0});

  @override
  Widget build(BuildContext context) => GestureDetector(
        onTap: onTap,
        child: Stack(children: [
          Container(
            width: 44,
            height: 44,
            decoration: BoxDecoration(
              color: Colors.white.withOpacity(0.1),
              borderRadius: BorderRadius.circular(12),
              border: Border.all(color: Colors.white.withOpacity(0.15)),
            ),
            child: Icon(icon, color: Colors.white70, size: 22),
          ),
          if (badge > 0)
            Positioned(
                top: 4,
                right: 4,
                child: Container(
                  width: 16,
                  height: 16,
                  decoration: const BoxDecoration(
                      color: Colors.orange, shape: BoxShape.circle),
                  child: Center(
                      child: Text("$badge",
                          style: const TextStyle(
                              color: Colors.white,
                              fontSize: 9,
                              fontWeight: FontWeight.bold))),
                )),
        ]),
      );
}

/// Glass card container
class _GlassCard extends StatelessWidget {
  final List<Widget> children;
  const _GlassCard({required this.children});

  @override
  Widget build(BuildContext context) => Container(
        decoration: BoxDecoration(
          color: Colors.white.withOpacity(0.06),
          borderRadius: BorderRadius.circular(18),
          border: Border.all(color: Colors.white.withOpacity(0.1)),
        ),
        child: Column(children: children),
      );
}

/// Glass switch list tile
class _GlassSwitch extends StatelessWidget {
  final IconData icon;
  final Color iconColor;
  final String title, subtitle;
  final bool value;
  final Function(bool) onChanged;
  const _GlassSwitch(
      {required this.icon,
      required this.iconColor,
      required this.title,
      required this.subtitle,
      required this.value,
      required this.onChanged});

  @override
  Widget build(BuildContext context) => SwitchListTile(
        secondary: Container(
            padding: const EdgeInsets.all(8),
            decoration: BoxDecoration(
                color: iconColor.withOpacity(0.15),
                borderRadius: BorderRadius.circular(8)),
            child: Icon(icon, color: iconColor, size: 20)),
        title: Text(title,
            style: const TextStyle(
                color: Colors.white, fontWeight: FontWeight.w600)),
        subtitle: Text(subtitle,
            style:
                TextStyle(color: Colors.white.withOpacity(0.5), fontSize: 12)),
        value: value,
        onChanged: onChanged,
        activeColor: const Color(0xFF4FC3F7),
      );
}

/// Glass tile
class _GlassTile extends StatelessWidget {
  final IconData icon;
  final Color iconColor;
  final String title;
  final Color? titleColor;
  final String? subtitle;
  final Widget? trailing;
  final VoidCallback? onTap;
  const _GlassTile(
      {required this.icon,
      required this.iconColor,
      required this.title,
      this.titleColor,
      this.subtitle,
      this.trailing,
      this.onTap});

  @override
  Widget build(BuildContext context) => ListTile(
        leading: Container(
            padding: const EdgeInsets.all(8),
            decoration: BoxDecoration(
                color: iconColor.withOpacity(0.15),
                borderRadius: BorderRadius.circular(8)),
            child: Icon(icon, color: iconColor, size: 20)),
        title: Text(title,
            style: TextStyle(
                color: titleColor ?? Colors.white,
                fontWeight: FontWeight.w600)),
        subtitle: subtitle != null
            ? Text(subtitle!,
                style: TextStyle(
                    color: Colors.white.withOpacity(0.5), fontSize: 12))
            : null,
        trailing: trailing ??
            (onTap != null
                ? const Icon(Icons.chevron_right, color: Colors.white38)
                : null),
        onTap: onTap,
      );
}

/// Glass divider
class _GlassDivider extends StatelessWidget {
  @override
  Widget build(BuildContext context) =>
      Divider(height: 1, color: Colors.white.withOpacity(0.08), indent: 56);
}

/// Glass dialog
class _GlassDialog extends StatelessWidget {
  final String title;
  final String? content;
  final Widget? contentWidget;
  final List<Widget> actions;
  const _GlassDialog(
      {required this.title,
      this.content,
      this.contentWidget,
      required this.actions});

  @override
  Widget build(BuildContext context) => Dialog(
        backgroundColor: Colors.transparent,
        child: Container(
          padding: const EdgeInsets.all(24),
          decoration: BoxDecoration(
            gradient: const LinearGradient(
                colors: [Color(0xFF111827), Color(0xFF0D1B2A)],
                begin: Alignment.topLeft,
                end: Alignment.bottomRight),
            borderRadius: BorderRadius.circular(24),
            border: Border.all(color: Colors.white.withOpacity(0.12)),
            boxShadow: [
              BoxShadow(color: Colors.black.withOpacity(0.5), blurRadius: 30)
            ],
          ),
          child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(title,
                    style: const TextStyle(
                        color: Colors.white,
                        fontSize: 18,
                        fontWeight: FontWeight.bold)),
                const SizedBox(height: 16),
                if (content != null)
                  Text(content!,
                      style: TextStyle(
                          color: Colors.white.withOpacity(0.7),
                          fontSize: 14,
                          height: 1.5)),
                if (contentWidget != null) contentWidget!,
                if (actions.isNotEmpty) ...[
                  const SizedBox(height: 20),
                  Row(
                      mainAxisAlignment: MainAxisAlignment.end,
                      children: actions
                          .map((a) => Padding(
                              padding: const EdgeInsets.only(left: 8),
                              child: a))
                          .toList()),
                ],
              ]),
        ),
      );
}

/// Glass input field
class _GlassInput extends StatelessWidget {
  final TextEditingController controller;
  final String label;
  final IconData icon;
  final bool numeric, obscure;
  final Widget? suffixIcon;
  const _GlassInput(
      {required this.controller,
      required this.label,
      required this.icon,
      this.numeric = false,
      this.obscure = false,
      this.suffixIcon});

  @override
  Widget build(BuildContext context) => Container(
        decoration: BoxDecoration(
            color: Colors.white.withOpacity(0.08),
            borderRadius: BorderRadius.circular(12),
            border: Border.all(color: Colors.white.withOpacity(0.15))),
        child: TextField(
          controller: controller,
          obscureText: obscure,
          keyboardType: numeric ? TextInputType.number : TextInputType.text,
          style: const TextStyle(color: Colors.white),
          decoration: InputDecoration(
            labelText: label,
            labelStyle: const TextStyle(color: Colors.white54),
            prefixIcon: Icon(icon, color: Colors.white38, size: 18),
            suffixIcon: suffixIcon,
            border: InputBorder.none,
            contentPadding:
                const EdgeInsets.symmetric(vertical: 14, horizontal: 12),
          ),
        ),
      );
}

/// Detail row in product dialog
class _DetailRow extends StatelessWidget {
  final String label, value;
  const _DetailRow(this.label, this.value);

  @override
  Widget build(BuildContext context) => Padding(
        padding: const EdgeInsets.symmetric(vertical: 6),
        child:
            Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
          Text(label,
              style: const TextStyle(color: Colors.white54, fontSize: 13)),
          Text(value,
              style: const TextStyle(
                  color: Colors.white,
                  fontSize: 13,
                  fontWeight: FontWeight.bold)),
        ]),
      );
}

/// Section label
class _SectionLabel extends StatelessWidget {
  final String text;
  const _SectionLabel(this.text);
  @override
  Widget build(BuildContext context) => Text(text,
      style: const TextStyle(
          color: Color(0xFF4FC3F7),
          fontSize: 13,
          fontWeight: FontWeight.w700,
          letterSpacing: 0.5));
}

/// Report mini card
class _ReportMiniCard extends StatelessWidget {
  final String label, value;
  final IconData icon;
  final Color color;
  const _ReportMiniCard(
      {required this.label,
      required this.value,
      required this.icon,
      required this.color});

  @override
  Widget build(BuildContext context) => Container(
        padding: const EdgeInsets.all(14),
        decoration: BoxDecoration(
            color: Colors.white.withOpacity(0.06),
            borderRadius: BorderRadius.circular(16),
            border: Border.all(color: color.withOpacity(0.2))),
        child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            mainAxisSize: MainAxisSize.min,
            children: [
              Container(
                  padding: const EdgeInsets.all(6),
                  decoration: BoxDecoration(
                      color: color.withOpacity(0.15),
                      borderRadius: BorderRadius.circular(8)),
                  child: Icon(icon, color: color, size: 16)),
              const SizedBox(height: 8),
              Text(value,
                  style: const TextStyle(
                      color: Colors.white,
                      fontSize: 16,
                      fontWeight: FontWeight.bold)),
              Text(label,
                  style: TextStyle(
                      color: Colors.white.withOpacity(0.5), fontSize: 10),
                  maxLines: 2,
                  overflow: TextOverflow.ellipsis),
            ]),
      );
}

// ══════════════════════════════════════════════════════════════════════════════
// Finance Section (expandable)
// ══════════════════════════════════════════════════════════════════════════════
class _FinanceDetail {
  final String label, value;
  final Color color;
  const _FinanceDetail(
      {required this.label, required this.value, required this.color});
}

class _ExpandableFinanceSection extends StatefulWidget {
  final String title;
  final IconData icon;
  final Color color;
  final double value, total;
  final List<_FinanceDetail> details;
  const _ExpandableFinanceSection(
      {required this.title,
      required this.icon,
      required this.color,
      required this.value,
      required this.total,
      required this.details});
  @override
  State<_ExpandableFinanceSection> createState() =>
      _ExpandableFinanceSectionState();
}

class _ExpandableFinanceSectionState extends State<_ExpandableFinanceSection>
    with SingleTickerProviderStateMixin {
  bool _expanded = false;
  late AnimationController _c;
  late Animation<double> _rotate, _height;

  @override
  void initState() {
    super.initState();
    _c = AnimationController(
        vsync: this, duration: const Duration(milliseconds: 300));
    _rotate = Tween<double>(begin: 0, end: 0.5)
        .animate(CurvedAnimation(parent: _c, curve: Curves.easeInOut));
    _height = CurvedAnimation(parent: _c, curve: Curves.easeInOut);
  }

  @override
  void dispose() {
    _c.dispose();
    super.dispose();
  }

  void _toggle() {
    setState(() => _expanded = !_expanded);
    _expanded ? _c.forward() : _c.reverse();
  }

  @override
  Widget build(BuildContext context) {
    final percent =
        widget.total > 0 ? (widget.value / widget.total).clamp(0.0, 1.0) : 0.0;
    return Container(
      decoration: BoxDecoration(
        color: Colors.white.withOpacity(0.06),
        borderRadius: BorderRadius.circular(16),
        border: Border.all(color: widget.color.withOpacity(0.25)),
      ),
      child: Column(children: [
        InkWell(
          onTap: _toggle,
          borderRadius: BorderRadius.circular(16),
          child: Padding(
            padding: const EdgeInsets.all(16),
            child: Row(children: [
              SizedBox(
                  width: 52,
                  height: 52,
                  child: CustomPaint(
                    painter:
                        _RingPainter(percent: percent, color: widget.color),
                    child: Center(
                        child: Text("${(percent * 100).toInt()}%",
                            style: TextStyle(
                                fontSize: 10,
                                fontWeight: FontWeight.bold,
                                color: widget.color))),
                  )),
              const SizedBox(width: 14),
              Expanded(
                  child: Column(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                    Text(widget.title,
                        style: const TextStyle(
                            color: Colors.white,
                            fontWeight: FontWeight.bold,
                            fontSize: 14)),
                    const SizedBox(height: 2),
                    Text("\$${widget.value.toInt()}",
                        style: TextStyle(
                            fontSize: 22,
                            fontWeight: FontWeight.w900,
                            color: widget.color)),
                  ])),
              RotationTransition(
                  turns: _rotate,
                  child: Icon(Icons.expand_more_rounded, color: widget.color)),
            ]),
          ),
        ),
        SizeTransition(
          sizeFactor: _height,
          child: Container(
            padding: const EdgeInsets.fromLTRB(16, 0, 16, 16),
            child: Column(children: [
              Divider(color: widget.color.withOpacity(0.2)),
              ...widget.details.map((d) => Padding(
                    padding: const EdgeInsets.symmetric(vertical: 5),
                    child: Row(
                        mainAxisAlignment: MainAxisAlignment.spaceBetween,
                        children: [
                          Row(children: [
                            Container(
                                width: 8,
                                height: 8,
                                decoration: BoxDecoration(
                                    color: d.color, shape: BoxShape.circle)),
                            const SizedBox(width: 8),
                            Text(d.label,
                                style: const TextStyle(
                                    fontSize: 12, color: Colors.white70)),
                          ]),
                          Text(d.value,
                              style: TextStyle(
                                  fontWeight: FontWeight.bold,
                                  fontSize: 12,
                                  color: d.color)),
                        ]),
                  )),
            ]),
          ),
        ),
      ]),
    );
  }
}

// ── Ring painter ───────────────────────────────────────────────────────────
class _RingPainter extends CustomPainter {
  final double percent;
  final Color color;
  _RingPainter({required this.percent, required this.color});

  @override
  void paint(Canvas canvas, Size size) {
    final cx = size.width / 2, cy = size.height / 2, r = size.width * 0.44;
    canvas.drawCircle(
        Offset(cx, cy),
        r,
        Paint()
          ..color = color.withOpacity(0.12)
          ..style = PaintingStyle.stroke
          ..strokeWidth = 5
          ..strokeCap = StrokeCap.round);
    canvas.drawArc(
        Rect.fromCircle(center: Offset(cx, cy), radius: r),
        -math.pi / 2,
        2 * math.pi * percent,
        false,
        Paint()
          ..color = color
          ..style = PaintingStyle.stroke
          ..strokeWidth = 5
          ..strokeCap = StrokeCap.round);
  }

  @override
  bool shouldRepaint(_RingPainter old) => old.percent != percent;
}

// ── Language option ────────────────────────────────────────────────────────
class _LangOption extends StatelessWidget {
  final String label, lang, current;
  final Function(String) onTap;
  const _LangOption(
      {required this.label,
      required this.lang,
      required this.current,
      required this.onTap});

  @override
  Widget build(BuildContext context) {
    final sel = lang == current;
    return ListTile(
      title: Text(label,
          style: TextStyle(
              color: sel ? const Color(0xFF4FC3F7) : Colors.white,
              fontWeight: sel ? FontWeight.bold : FontWeight.normal)),
      trailing: sel
          ? const Icon(Icons.check_rounded, color: Color(0xFF4FC3F7))
          : null,
      onTap: () => onTap(lang),
    );
  }
}