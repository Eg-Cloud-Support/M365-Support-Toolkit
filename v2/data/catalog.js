/* M365 Support Toolkit — site data (categories, problems, scripts)
   File: data/catalog.js   Version: 1.1.0-preview
   To add a script later: add one entry to "scripts" below. No HTML changes needed. */
window.M365TK_DATA = {
  config: {
    // true while the new site is in preview: empty categories / problems show "Coming soon".
    // At launch this becomes false: anything without tools is hidden.
    previewMode: true,
    // Where the site lives (used for share links and "Copy the steps").
    siteUrl: "https://eg-cloud-support.github.io/M365-Support-Toolkit/v2/",
    // GitHub repo (used for "Last updated" and the "Open on GitHub" fallback).
    repo: "Eg-Cloud-Support/M365-Support-Toolkit",
    branch: "main",
    // Where the .ps1 files are, relative to this site folder.
    // Preview (site in /v2/): "../"   ·   After launch (site in the root): ""
    scriptsBase: "../"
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

  /* Scripts. Only Get-UserInfo for now (site preview).
     status: "planned" = page + simulation only, downloads closed.  "ready" = everything open.
     version / updated are filled when the script itself is written and tested. */
  scripts: [
    { id: "Get-UserInfo", file: "Get-UserInfo.ps1", type: "check", category: "users",
      status: "planned", version: null, updated: null,
      name: { en: "Get user info", ar: "معلومات المستخدم", eg: "معلومات اليوزر" },
      summary: { en: "Collects everything Microsoft 365 knows about one user into one clear report.", ar: "يجمع كل ما يعرفه Microsoft 365 عن مستخدم واحد في تقرير واحد واضح.", eg: "بيجمع كل حاجة Microsoft 365 عارفها عن يوزر واحد في تقرير واحد واضح." },
      keywords: { en: ["user info", "user details", "account", "profile", "sign-in logs", "last sign-in", "mfa", "licenses", "groups", "admin roles", "devices", "mailbox size", "mailbox permissions", "forwarding", "inbox rules", "out of office", "onedrive", "message trace"], ar: ["معلومات المستخدم", "آخر تسجيل دخول", "المجموعات", "الأجهزة", "حجم صندوق البريد", "الصلاحيات"], eg: ["معلومات يوزر", "اخر مرة دخل", "الجروبات بتاعته", "الاجهزة بتاعته", "مساحة الميل", "اللايسنس بتاعه"] },

      what: {
        en: "You type one user's email. The tool reads everything Microsoft 365 knows about that user: account, sign-ins, security, licenses, groups, devices, mailbox and more. Then it puts it all in one report that starts with what needs your attention.",
        ar: "تكتب البريد الإلكتروني لمستخدم واحد، فتقرأ الأداة كل ما يعرفه Microsoft 365 عنه: الحساب، وعمليات الدخول، والأمان، والتراخيص، والمجموعات، والأجهزة، وصندوق البريد وغير ذلك. ثم تجمع كل هذا في تقرير واحد يبدأ بما يحتاج إلى انتباهك.",
        eg: "بتكتب إيميل يوزر واحد، والأداة بتقرا كل حاجة Microsoft 365 عارفها عنه: الحساب، والـ Sign-ins، والأمان، واللايسنسز، والجروبات، والأجهزة، والـ Mailbox وحاجات تانية. وبعدين بتحط ده كله في تقرير واحد بيبدأ بالحاجات اللي محتاج تاخد بالك منها."
      },
      when: {
        en: ["A user can't sign in and you need to know why.", "You need a full picture of one user before a change, an audit or a support case.", "You suspect someone else can read the user's email, or email is being forwarded.", "An employee is leaving and you want a record of everything first."],
        ar: ["مستخدم لا يستطيع تسجيل الدخول وتريد معرفة السبب.", "تحتاج صورة كاملة عن مستخدم قبل تغيير، أو مراجعة، أو حالة دعم.", "تشك أن شخصًا آخر يقرأ بريد المستخدم، أو أن البريد تتم إعادة توجيهه.", "موظف سيغادر وتريد سجلًا بكل شيء أولًا."],
        eg: ["يوزر مش عارف يعمل Sign in وعايز تعرف ليه.", "محتاج صورة كاملة عن يوزر قبل تغيير، أو مراجعة، أو Case دعم.", "شاكك إن حد تاني بيقرا إيميل اليوزر، أو إن الإيميل بيتحوّل لمكان تاني.", "موظف هيمشي وعايز تسجّل كل حاجة عنه الأول."]
      },
      asks: {
        en: ["The first time only: may it install the needed modules for your account? (Y/N)", "Sign in with your admin account (Microsoft sign-in window).", "Which user? Type the email or UPN.", "Quick or Full? Quick = the essentials. Full = everything (takes longer)."],
        ar: ["في المرة الأولى فقط: هل تسمح بتثبيت الوحدات المطلوبة لحسابك؟ (Y/N)", "سجّل الدخول بحساب Admin (نافذة تسجيل الدخول من Microsoft).", "أي مستخدم؟ اكتب البريد الإلكتروني أو الـ UPN.", "Quick أم Full؟ Quick = الأساسيات. Full = كل شيء (يستغرق وقتًا أطول)."],
        eg: ["أول مرة بس: تسمح يسطّب الـ Modules المطلوبة لحسابك؟ (Y/N)", "اعمل Sign in بحساب الـ Admin (شاشة الدخول بتاعة Microsoft).", "أنهي يوزر؟ اكتب الإيميل أو الـ UPN.", "Quick ولا Full؟ Quick = الأساسيات. Full = كل حاجة (بياخد وقت أطول)."]
      },
      notes: {
        en: ["Read-only: it never changes anything in your tenant.", "Parts that need a license you don't have are marked Skipped with the reason. The rest still runs.", "The window stays open until you press Enter, even if something fails."],
        ar: ["قراءة فقط: لا تغيّر أي شيء في الـ Tenant.", "الأجزاء التي تحتاج ترخيصًا غير موجود لديك يُكتب عليها Skipped مع السبب، ويستمر الباقي.", "تبقى النافذة مفتوحة حتى تضغط Enter، حتى لو حدث خطأ."],
        eg: ["قراية بس: مش بتغيّر أي حاجة في الـ Tenant.", "الأجزاء اللي محتاجة لايسنس مش عندك بيتكتب عليها Skipped ومعاها السبب، والباقي بيكمّل.", "الشباك بيفضل مفتوح لحد ما تدوس Enter، حتى لو حصل Error."]
      },

      /* What it collects. mode: "q" = Quick and Full, "f" = Full only. needs = extra license/service (same text in all languages). */
      collects: [
        { mode: "q", needs: "",
          part: { en: "Profile", ar: "الملف الشخصي", eg: "البروفايل" },
          items: { en: "All profile fields, job title, department, office, phone, manager, direct reports, extension attributes.", ar: "كل حقول الملف الشخصي، والمسمى الوظيفي، والقسم، والمكتب، والهاتف، والمدير، والتابعون له، وExtension attributes.", eg: "كل خانات البروفايل، والـ Job title، والقسم، والمكتب، والتليفون، والمدير، واللي تبعه، والـ Extension attributes." } },
        { mode: "q", needs: "",
          part: { en: "Account status", ar: "حالة الحساب", eg: "حالة الحساب" },
          items: { en: "Enabled or blocked, created date, last password change, password policy, synced from on-premises or cloud-only.", ar: "مفعّل أم محظور، وتاريخ الإنشاء، وآخر تغيير لكلمة المرور، وسياسة كلمة المرور، ومُزامَن من on-premises أم سحابي فقط.", eg: "شغال ولا مقفول، واتعمل إمتى، وآخر مرة الباسورد اتغيّر، وسياسة الباسورد، وجاي Sync من on-premises ولا Cloud بس." } },
        { mode: "q", needs: "Entra ID P1",
          part: { en: "Last sign-in", ar: "آخر تسجيل دخول", eg: "آخر Sign-in" },
          items: { en: "Last interactive and non-interactive sign-in.", ar: "آخر تسجيل دخول تفاعلي وغير تفاعلي.", eg: "آخر دخول تفاعلي وغير تفاعلي." } },
        { mode: "f", needs: "Entra ID P1",
          part: { en: "Sign-in history", ar: "سجل تسجيل الدخول", eg: "سجل الـ Sign-ins" },
          items: { en: "Last 30 days: where from, which device and app, success or failure, and the failure reason.", ar: "آخر 30 يومًا: من أين، وأي جهاز وتطبيق، ونجح أم فشل، وسبب الفشل.", eg: "آخر 30 يوم: منين، وأنهي جهاز وأبلكيشن، ونجح ولا فشل، وسبب الفشل." } },
        { mode: "q", needs: "",
          part: { en: "MFA", ar: "MFA", eg: "الـ MFA" },
          items: { en: "Registered sign-in methods (Authenticator app, phone, FIDO2 key and others).", ar: "طرق تسجيل الدخول المسجّلة (تطبيق Authenticator، والهاتف، ومفتاح FIDO2 وغيرها).", eg: "طرق الدخول المتسجّلة (Authenticator app، والتليفون، ومفتاح FIDO2 وغيرهم)." } },
        { mode: "f", needs: "Entra ID P2",
          part: { en: "Risk", ar: "المخاطر", eg: "الـ Risk" },
          items: { en: "Risky user status and risk detections.", ar: "حالة المستخدم الخطِر، واكتشافات المخاطر.", eg: "هل اليوزر عليه Risk، والـ Risk detections." } },
        { mode: "f", needs: "Entra ID P1",
          part: { en: "Conditional Access", ar: "Conditional Access", eg: "الـ Conditional Access" },
          items: { en: "Policies that apply to this user.", ar: "السياسات التي تنطبق على هذا المستخدم.", eg: "الـ Policies اللي بتنطبق على اليوزر ده." } },
        { mode: "q", needs: "",
          part: { en: "Admin roles", ar: "أدوار المسؤول", eg: "الـ Admin roles" },
          items: { en: "Active admin roles, and eligible roles in PIM.", ar: "أدوار المسؤول النشطة، والأدوار المؤهلة في PIM.", eg: "الـ Admin roles الشغالة، والـ Roles الـ Eligible في PIM." },
          needsNote: { en: "PIM part: Entra ID P2", ar: "جزء PIM: Entra ID P2", eg: "جزء الـ PIM: Entra ID P2" } },
        { mode: "q", needs: "",
          part: { en: "Licenses", ar: "التراخيص", eg: "اللايسنسز" },
          items: { en: "Every license by its clear name, and which services inside it are on or off.", ar: "كل ترخيص باسمه الواضح، والخدمات المفعّلة والمعطّلة داخله.", eg: "كل لايسنس باسمه المفهوم، وأنهي Services جواه شغالة وأنهي مقفولة." } },
        { mode: "q", needs: "",
          part: { en: "Groups and Teams", ar: "المجموعات وTeams", eg: "الجروبات والتيمز" },
          items: { en: "Direct and nested memberships, and groups this user owns.", ar: "العضويات المباشرة وغير المباشرة، والمجموعات التي يملكها.", eg: "العضوية المباشرة وغير المباشرة، والجروبات اللي هو Owner عليها." } },
        { mode: "f", needs: "",
          part: { en: "Devices", ar: "الأجهزة", eg: "الأجهزة" },
          items: { en: "Registered and joined devices. With Intune: compliance status.", ar: "الأجهزة المسجّلة والمنضمّة. ومع Intune: حالة الامتثال.", eg: "الأجهزة المتسجّلة والمتوصلة. ولو فيه Intune: حالة الـ Compliance." },
          needsNote: { en: "Compliance part: Intune", ar: "جزء الامتثال: Intune", eg: "جزء الـ Compliance: Intune" } },
        { mode: "f", needs: "",
          part: { en: "Apps and consents", ar: "التطبيقات والموافقات", eg: "الأبلكيشنز والـ Consents" },
          items: { en: "Apps this user gave consent to, and what permissions they got.", ar: "التطبيقات التي وافق لها المستخدم، والصلاحيات التي حصلت عليها.", eg: "الأبلكيشنز اللي اليوزر وافق لها، وخدت صلاحيات إيه." } },
        { mode: "q", needs: "Exchange Online",
          part: { en: "Mailbox", ar: "صندوق البريد", eg: "الـ Mailbox" },
          items: { en: "Type, size and quota, archive, litigation hold, retention policy.", ar: "النوع، والحجم والحد الأقصى، والأرشيف، وLitigation hold، وسياسة الاحتفاظ.", eg: "النوع، والحجم من الـ Quota، والـ Archive، والـ Litigation hold، والـ Retention policy." } },
        { mode: "q", needs: "Exchange Online",
          part: { en: "Email settings", ar: "إعدادات البريد", eg: "إعدادات الإيميل" },
          items: { en: "Forwarding, inbox rules (including hidden ones), out of office, POP / IMAP / SMTP AUTH.", ar: "إعادة التوجيه، وقواعد البريد (ومنها المخفية)، والرد التلقائي، وPOP / IMAP / SMTP AUTH.", eg: "الـ Forwarding، والـ Inbox rules (حتى المخفية)، والـ Out of office، والـ POP / IMAP / SMTP AUTH." } },
        { mode: "q", needs: "Exchange Online",
          part: { en: "Mailbox permissions", ar: "صلاحيات صندوق البريد", eg: "صلاحيات الـ Mailbox" },
          items: { en: "Who has Full Access, Send As or Send on behalf, and calendar permissions.", ar: "من لديه Full Access أو Send As أو Send on behalf، وصلاحيات التقويم.", eg: "مين عنده Full Access أو Send As أو Send on behalf، وصلاحيات الـ Calendar." } },
        { mode: "f", needs: "Exchange Online",
          part: { en: "Mobile devices", ar: "الأجهزة المحمولة", eg: "الموبايلات" },
          items: { en: "Phones and tablets connected to the mailbox.", ar: "الهواتف والأجهزة اللوحية المتصلة بصندوق البريد.", eg: "الموبايلات والتابلت المتوصلة بالـ Mailbox." } },
        { mode: "f", needs: "Exchange Online",
          part: { en: "Message trace", ar: "تتبّع الرسائل", eg: "تتبّع الإيميلات" },
          items: { en: "Emails sent and received in the last 10 days: who, when and status (not the content).", ar: "الرسائل المرسلة والمستلمة في آخر 10 أيام: من، ومتى، والحالة (دون المحتوى).", eg: "الإيميلات اللي اتبعتت واتستلمت آخر 10 أيام: مين، وإمتى، والحالة (من غير المحتوى)." } },
        { mode: "f", needs: "",
          part: { en: "OneDrive and activity", ar: "OneDrive والنشاط", eg: "الـ OneDrive والنشاط" },
          items: { en: "OneDrive storage used, and last activity in Outlook, Teams and OneDrive.", ar: "مساحة OneDrive المستخدمة، وآخر نشاط في Outlook وTeams وOneDrive.", eg: "مساحة الـ OneDrive المستخدمة، وآخر استخدام لـ Outlook و Teams و OneDrive." } }
      ],
      notCollected: {
        en: ["Passwords: Microsoft 365 never shows them to anyone.", "The content of emails, chats or files.", "Sign-ins older than 30 days: Microsoft keeps only 30 days."],
        ar: ["كلمات المرور: لا يعرضها Microsoft 365 لأي أحد.", "محتوى الرسائل أو المحادثات أو الملفات.", "عمليات الدخول الأقدم من 30 يومًا: تحتفظ Microsoft بآخر 30 يومًا فقط."],
        eg: ["الباسوردات: Microsoft 365 مش بيظهرها لأي حد.", "محتوى الإيميلات أو الشات أو الملفات.", "الـ Sign-ins الأقدم من 30 يوم: Microsoft بتحتفظ بآخر 30 يوم بس."]
      },

      permissions: {
        en: ["Recommended: Global Reader. It can read everything and change nothing.", "If a part can't be read with your role, it is marked Skipped and the report tells you which role is missing."],
        ar: ["المقترح: Global Reader، لأنه يقرأ كل شيء ولا يغيّر أي شيء.", "إذا تعذّرت قراءة جزء بالدور الذي لديك، فسيُكتب عليه Skipped، ويخبرك التقرير بالدور الناقص."],
        eg: ["المقترح: Global Reader، لأنه بيقرا كل حاجة ومش بيغيّر أي حاجة.", "لو جزء مش عارف يتقري بالـ Role اللي معاك، هيتكتب عليه Skipped، والتقرير هيقولك الـ Role الناقص."]
      },
      licenses: ["Entra ID P1", "Entra ID P2", "Intune"],
      outputs: ["docx", "xlsx", "json", "html", "log", "fp"],

      /* Simulation: what the customer sees in PowerShell (always English, like the real console). */
      sim: [
        ["cmd", "PS C:\\Users\\Admin> & ([scriptblock]::Create((Get-Content -Raw -Encoding UTF8 \"$HOME\\Downloads\\Get-UserInfo.ps1\")))"],
        ["blank", ""],
        ["head", "  Get user info"],
        ["dim",  "  Get-UserInfo  ·  24 Dec 2026  15:30"],
        ["blank", ""],
        ["step", "[1/4] Getting PowerShell ready"],
        ["ok",   "  ✓ TLS 1.2"],
        ["ask",  "  The module ExchangeOnlineManagement is missing. Install it for your account only? (Y/N, Enter = Y): ", "Y"],
        ["ok",   "  ✓ Microsoft.Graph is ready"],
        ["ok",   "  ✓ ExchangeOnlineManagement installed"],
        ["blank", ""],
        ["step", "[2/4] Sign in"],
        ["dim",  "  A Microsoft sign-in window is open. Sign in with your admin account."],
        ["ok",   "  ✓ Signed in to Contoso Ltd (contoso.onmicrosoft.com)"],
        ["ok",   "  ✓ Welcome, Admin User (admin@contoso.com)"],
        ["blank", ""],
        ["ask",  "  Which user? Type the email or UPN: ", "sara.ali@contoso.com"],
        ["ok",   "  ✓ Found: Sara Ali · Sales Manager"],
        ["blank", ""],
        ["ask",  "  1 = Quick (the essentials)   2 = Full (everything)   (Enter = 1): ", "2"],
        ["blank", ""],
        ["step", "[3/4] Reading (nothing is changed)"],
        ["ok",   "  ✓ Profile and account status"],
        ["ok",   "  ✓ Licenses: Microsoft 365 Business Premium"],
        ["ok",   "  ✓ Groups and Teams: 14"],
        ["ok",   "  ✓ MFA: 2 methods registered"],
        ["warn", "  ! Sign-ins: 3 failed sign-ins in the last 7 days"],
        ["skip", "  - Risk: Skipped (needs Entra ID P2)"],
        ["ok",   "  ✓ Mailbox: 38.2 GB of 50 GB"],
        ["high", "  ! Forwarding: email is forwarded to an outside address"],
        ["ok",   "  ✓ Inbox rules: 4 (1 hidden)"],
        ["ok",   "  ✓ Devices: 3"],
        ["ok",   "  ✓ Message trace: 412 emails in 10 days"],
        ["blank", ""],
        ["step", "[4/4] Saving reports"],
        ["dim",  "  Desktop\\M365 Toolkit Reports\\Get-UserInfo 2026-12-24 1530\\"],
        ["ok",   "  ✓ Report.docx   ✓ Report.xlsx   ✓ Report.json   ✓ Report.html"],
        ["ok",   "  ✓ Activity log.json   ✓ Activity log fingerprint.txt"],
        ["blank", ""],
        ["result", "  Result: 1 item needs attention, 1 to check. Open Report.docx → \"What to do now\"."],
        ["blank", ""],
        ["dim",  "  Press Enter to close this window..."]
      ],
      sample: [
        { sev: "high",
          text: { en: "Email is forwarded to an outside address.", ar: "تتم إعادة توجيه البريد إلى عنوان خارجي.", eg: "الإيميل بيتحوّل لعنوان برا الشركة." },
          next: { en: "Ask the user if they set this up. If not, remove the forwarding and treat the account as possibly hacked.", ar: "اسأل المستخدم هل أعدّ ذلك بنفسه. إن لم يكن، أزل إعادة التوجيه وتعامل مع الحساب على أنه قد يكون مخترقًا.", eg: "اسأل اليوزر هو اللي عامله ولا لأ. لو مش هو، شيل الـ Forwarding واتعامل مع الحساب على إنه ممكن يكون اتهكر." } },
        { sev: "warn",
          text: { en: "3 failed sign-ins in the last 7 days.", ar: "3 محاولات دخول فاشلة في آخر 7 أيام.", eg: "3 مرات دخول فاشلة آخر 7 أيام." },
          next: { en: "Check the reason and location in the Sign-ins table.", ar: "راجع السبب والمكان في جدول عمليات الدخول.", eg: "شوف السبب والمكان في جدول الـ Sign-ins." } },
        { sev: "info",
          text: { en: "Risk was skipped: needs Entra ID P2.", ar: "تم تخطّي المخاطر: يحتاج إلى Entra ID P2.", eg: "الـ Risk اتعمله Skip: محتاج Entra ID P2." },
          next: { en: "Nothing to do. This is shown so you know what was not checked.", ar: "لا شيء مطلوب. يظهر هذا لتعرف ما الذي لم يُفحص.", eg: "مفيش حاجة مطلوبة. ده ظاهر عشان تعرف إيه اللي ماتفحصش." } },
        { sev: "ok",
          text: { en: "MFA is set up with 2 methods.", ar: "MFA مُعدّ بطريقتين.", eg: "الـ MFA متظبط بطريقتين." },
          next: { en: "Nothing to do.", ar: "لا شيء مطلوب.", eg: "مفيش حاجة مطلوبة." } }
      ]
    }
  ]
};
