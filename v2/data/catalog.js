/* M365 Support Toolkit — site data (categories, problems, scripts)
   File: data/catalog.js   Version: 1.0.0-preview
   To add a script later: add one entry to "scripts" below. No HTML changes needed. */
window.M365TK_DATA = {
  config: {
    // true while the new site is in preview: empty categories / problems show "Coming soon".
    // At launch this becomes false: anything without tools is hidden.
    previewMode: true
  },

  categories: [
    { id: "overview", icon: "activity",
      name: { en: "Tenant overview & health", ar: "نظرة عامة وصحة الـ Tenant", eg: "نظرة عامة وصحة الـ Tenant" },
      desc: { en: "A full picture of your tenant and what needs attention.", ar: "صورة كاملة عن الـ Tenant وما يحتاج إلى انتباه.", eg: "صورة كاملة عن الـ Tenant وإيه اللي محتاج تاخد بالك منه." } },
    { id: "users", icon: "user",
      name: { en: "Users & Sign-in", ar: "المستخدمون وتسجيل الدخول", eg: "اليوزرز والـ Sign-in" },
      desc: { en: "Accounts, sign-in problems, MFA and user details.", ar: "الحسابات، ومشكلات تسجيل الدخول، وMFA، وتفاصيل المستخدمين.", eg: "الحسابات، ومشاكل الدخول، والـ MFA، وتفاصيل اليوزرز." } },
    { id: "email", icon: "mail",
      name: { en: "Email & Exchange", ar: "البريد وExchange", eg: "الإيميل والـ Exchange" },
      desc: { en: "Mailboxes, delivery, forwarding and permissions.", ar: "صناديق البريد، ووصول الرسائل، وإعادة التوجيه، والصلاحيات.", eg: "الـ Mailboxes، ووصول الإيميلات، والـ Forwarding، والصلاحيات." } },
    { id: "licenses", icon: "key",
      name: { en: "Licenses", ar: "التراخيص (Licenses)", eg: "اللايسنسز" },
      desc: { en: "Who has which license and what is unused.", ar: "من لديه أي ترخيص، وما غير المستخدم.", eg: "مين معاه أنهي لايسنس، وإيه اللي مش مستخدم." } },
    { id: "security", icon: "shield",
      name: { en: "Security", ar: "الأمان", eg: "الأمان" },
      desc: { en: "Admins, risky sign-ins and Conditional Access.", ar: "المسؤولون، وعمليات الدخول الخطرة، وConditional Access.", eg: "الـ Admins، والدخول اللي فيه Risk، والـ Conditional Access." } },
    { id: "guests", icon: "users",
      name: { en: "Guests & Sharing", ar: "الضيوف والمشاركة", eg: "الـ Guests والمشاركة" },
      desc: { en: "External users and what is shared outside.", ar: "المستخدمون الخارجيون وما تتم مشاركته خارج المؤسسة.", eg: "اليوزرز اللي من برا، وإيه اللي متشيّر برا الشركة." } },
    { id: "teams", icon: "message",
      name: { en: "Teams & SharePoint", ar: "Teams وSharePoint", eg: "Teams والـ SharePoint" },
      desc: { en: "Teams, sites, owners and storage.", ar: "الفرق، والمواقع، والمالكون، والمساحة.", eg: "التيمز، والسايتس، والـ Owners، والمساحة." } },
    { id: "dns", icon: "globe",
      name: { en: "Domain & DNS", ar: "الدومين وDNS", eg: "الدومين والـ DNS" },
      desc: { en: "Domains, MX, SPF, DKIM and DMARC.", ar: "الدومينات وMX وSPF وDKIM وDMARC.", eg: "الدومينات والـ MX والـ SPF والـ DKIM والـ DMARC." } }
  ],

  /* "What's your problem?" cards. tools = script ids that solve it.
     keywords are used by the search box (all 3 languages are always searched). */
  problems: [
    { id: "user-everything", icon: "user", tools: ["Get-UserInfo"], category: "users",
      title: { en: "I need everything about one user", ar: "أحتاج كل المعلومات عن مستخدم", eg: "عايز أعرف كل حاجة عن يوزر" },
      desc: { en: "Account, licenses, groups, mailbox, devices and sign-ins in one report.", ar: "الحساب والتراخيص والمجموعات وصندوق البريد والأجهزة وعمليات الدخول في تقرير واحد.", eg: "الحساب واللايسنسز والجروبات والـ Mailbox والأجهزة والـ Sign-ins في تقرير واحد." },
      keywords: { en: ["everything about a user", "user details", "user info", "user report", "full user report"], ar: ["كل المعلومات عن مستخدم", "تفاصيل المستخدم", "تقرير مستخدم"], eg: ["كل حاجة عن يوزر", "بيانات اليوزر", "تفاصيل يوزر", "تقرير عن يوزر"] } },
    { id: "cant-sign-in", icon: "login", tools: ["Get-UserInfo"], category: "users",
      title: { en: "A user can't sign in", ar: "مستخدم لا يستطيع تسجيل الدخول", eg: "يوزر مش عارف يعمل Sign in" },
      desc: { en: "See account status, MFA methods and recent sign-in failures.", ar: "اعرف حالة الحساب، وطرق MFA، وآخر محاولات الدخول الفاشلة.", eg: "اعرف حالة الحساب، والـ MFA، وآخر مرات الدخول اللي فشلت." },
      keywords: { en: ["can't sign in", "cannot login", "login failed", "sign-in error", "blocked account", "mfa problem", "locked out"], ar: ["لا يستطيع تسجيل الدخول", "فشل تسجيل الدخول", "الحساب مقفل", "مشكلة MFA"], eg: ["مش عارف يدخل", "مش عارف يسجل دخول", "الدخول بيفشل", "الحساب مقفول", "مشكلة في ال mfa"] } },
    { id: "mailbox-access", icon: "lock", tools: ["Get-UserInfo"], category: "email",
      title: { en: "Who can access a mailbox?", ar: "من يملك صلاحية على صندوق بريد؟", eg: "مين عنده صلاحية على Mailbox؟" },
      desc: { en: "Full Access, Send As, forwarding and inbox rules for one user.", ar: "صلاحيات Full Access وSend As وإعادة التوجيه وقواعد البريد لمستخدم واحد.", eg: "الـ Full Access والـ Send As والـ Forwarding والـ Inbox rules ليوزر واحد." },
      keywords: { en: ["mailbox permissions", "who has access", "full access", "send as", "forwarding", "inbox rules", "emails forwarded"], ar: ["صلاحيات صندوق البريد", "من لديه صلاحية", "إعادة توجيه البريد", "قواعد البريد"], eg: ["مين عنده صلاحية على الميل", "الميل بيتحول", "فورورد", "رولز الميل", "صلاحيات الميل بوكس"] } },
    { id: "mail-not-delivered", icon: "send", tools: [], category: "email",
      title: { en: "Emails are not delivered", ar: "الرسائل لا تصل", eg: "الإيميلات مش بتوصل" },
      desc: { en: "Find where outgoing or incoming email stops.", ar: "اعرف أين تتوقف الرسائل الصادرة أو الواردة.", eg: "اعرف الإيميل الطالع أو الداخل بيقف فين." },
      keywords: { en: ["emails not delivered", "mail not arriving", "bounce", "ndr", "not receiving email"], ar: ["الرسائل لا تصل", "البريد لا يصل", "رسالة مرتجعة"], eg: ["الايميل مش بيوصل", "الميل مش بيوصل", "الميل راجع", "مش بيستلم ايميلات"] } },
    { id: "spam", icon: "alert", tools: [], category: "dns",
      title: { en: "Our emails go to spam", ar: "رسائلنا تذهب إلى Spam", eg: "الإيميلات بتاعتنا بتروح Spam" },
      desc: { en: "Check SPF, DKIM and DMARC for your domain.", ar: "افحص SPF وDKIM وDMARC للدومين الخاص بك.", eg: "افحص الـ SPF والـ DKIM والـ DMARC للدومين بتاعك." },
      keywords: { en: ["emails go to spam", "junk", "spf", "dkim", "dmarc"], ar: ["الرسائل تذهب إلى السبام", "البريد المزعج"], eg: ["الايميلات بتروح سبام", "بتروح جانك", "سبام"] } },
    { id: "employee-left", icon: "userx", tools: [], category: "users",
      title: { en: "An employee left the company", ar: "موظف ترك الشركة", eg: "موظف ساب الشركة" },
      desc: { en: "Block the account, keep the mailbox and free the license safely.", ar: "أوقف الحساب، واحتفظ بصندوق البريد، وحرّر الترخيص بأمان.", eg: "اقفل الحساب، واحتفظ بالـ Mailbox، وفضّي اللايسنس بأمان." },
      keywords: { en: ["employee left", "offboarding", "leaver", "disable user"], ar: ["موظف ترك الشركة", "إيقاف حساب موظف"], eg: ["موظف ساب الشركة", "موظف مشي", "اقفل حساب موظف"] } },
    { id: "licenses", icon: "key", tools: [], category: "licenses",
      title: { en: "License questions", ar: "أسئلة عن التراخيص", eg: "أسئلة عن اللايسنسز" },
      desc: { en: "Who has what, and which licenses are paid but unused.", ar: "من لديه أي ترخيص، وما التراخيص المدفوعة غير المستخدمة.", eg: "مين معاه إيه، وأنهي لايسنسز مدفوعة ومش مستخدمة." },
      keywords: { en: ["license report", "unused licenses", "assign license"], ar: ["تقرير التراخيص", "تراخيص غير مستخدمة"], eg: ["لايسنس", "اللايسنسز", "لايسنسز مش مستخدمة"] } },
    { id: "hacked", icon: "shield", tools: [], category: "security",
      title: { en: "An account looks hacked", ar: "حساب يبدو مخترقًا", eg: "حساب شكله اتهكر" },
      desc: { en: "Check risky sign-ins, new rules and admin roles.", ar: "افحص عمليات الدخول الخطرة، والقواعد الجديدة، وأدوار المسؤولين.", eg: "افحص الدخول اللي فيه Risk، والـ Rules الجديدة، والـ Admin roles." },
      keywords: { en: ["hacked", "compromised account", "suspicious sign-in", "risky user"], ar: ["حساب مخترق", "دخول مشبوه"], eg: ["الحساب اتهكر", "حد دخل على الحساب", "دخول غريب"] } }
  ],

  /* Scripts. Only Get-UserInfo for now (site preview). Version and date are filled
     when the script itself is written and tested. */
  scripts: [
    { id: "Get-UserInfo", file: "Get-UserInfo.ps1", type: "check", category: "users",
      version: null, updated: null,
      name: { en: "Get user info", ar: "معلومات المستخدم", eg: "معلومات اليوزر" },
      summary: { en: "Collects everything Microsoft 365 knows about one user into one clear report.", ar: "يجمع كل ما يعرفه Microsoft 365 عن مستخدم واحد في تقرير واحد واضح.", eg: "بيجمع كل حاجة Microsoft 365 عارفها عن يوزر واحد في تقرير واحد واضح." },
      keywords: { en: ["user info", "user details", "account", "profile", "sign-in logs", "last sign-in", "mfa", "licenses", "groups", "admin roles", "devices", "mailbox size", "mailbox permissions", "forwarding", "inbox rules", "out of office", "onedrive", "message trace"], ar: ["معلومات المستخدم", "آخر تسجيل دخول", "المجموعات", "الأجهزة", "حجم صندوق البريد", "الصلاحيات"], eg: ["معلومات يوزر", "اخر مرة دخل", "الجروبات بتاعته", "الاجهزة بتاعته", "مساحة الميل", "اللايسنس بتاعه"] } }
  ]
};
