"use client";

import { useState, useEffect, useCallback } from "react";
import type { User } from "@supabase/supabase-js";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  BorderStyle,
} from "docx";
import { supabase } from "./lib/supabase";

interface LetterTemplate {
  id: string;
  name: string;
  recipient: string;
  subject: string;
  body: string;
  closing: string;
}

interface SavedLetter {
  id: string;
  org_name: string;
  department: string;
  ref_number: string;
  letter_date: string;
  recipient: string;
  subject: string;
  body: string;
  closing: string;
  sender_name: string;
  sender_title: string;
  created_at: string;
}

const TEMPLATES: LetterTemplate[] = [
  {
    id: "memo",
    name: "مذكرة إدارية داخلية",
    recipient: "السيد الأستاذ / مدير إدارة الموارد البشرية",
    subject: "طلب إجراء إداري داخلي",
    body: `بالإشارة إلى الموضوع أعلاه، نرفع لسيادتكم هذه المذكرة بخصوص [اذكر تفاصيل الطلب هنا].

وعليه، نرجو من سيادتكم التكرم بالموافقة والتوجيه بما ترونه مناسباً لاستكمال الإجراءات اللازمة وفق اللوائح المعتمدة.`,
    closing: "وتفضلوا بقبول فائق الاحترام والتقدير،،،",
  },
  {
    id: "leave",
    name: "طلب إجازة رسمية",
    recipient: "السيد المهندس / مدير الإدارة",
    subject: "طلب الحصول على إجازة اعتيادية",
    body: `أتقدم لسيادتكم بطلب الموافقة على منحي إجازة اعتيادية لمدة [عدد الأيام] أيام، تبدأ من تاريخ [تاريخ البداية] وتنتهي في تاريخ [تاريخ النهاية]، على أن أعود لمباشرة العمل يوم [يوم العودة].

وأفيد سيادتكم بأنه تم التنسيق لتسليم المهام العاجلة للزميل [اسم الزميل] خلال فترة غيابي لضمان سير العمل دون تأخير.`,
    closing: "ولسيادتكم جزيل الشكر والتقدير،،،",
  },
  {
    id: "external",
    name: "خطاب لجهة خارجية",
    recipient: "السادة / [اسم الجهة أو الشركة]",
    subject: "التعاون والتنسيق بشأن [اسم المشروع أو الموضوع]",
    body: `نهديكم أطيب التحيات، وبالإشارة إلى [سبب المراسلة أو خطابكم رقم ...]، نود إحاطتكم علماً بأن [تفاصيل الموضوع والرسالة المطلوبة].

نأمل التكرم بموافاتنا بردكم الكريم في أقرب وقت ممكن لاستكمال خطوات التنسيق المشترك بين الجانبين.`,
    closing: "وتفضلوا بقبول وافر التحية والاحترام،،،",
  },
  {
    id: "assignment",
    name: "تكليف بمهمة عمل",
    recipient: "السيد / [اسم الموظف]",
    subject: "قرار تكليف بمهمة عمل رسمية",
    body: `بناءً على مقتضيات مصلحة العمل، تقرر تكليفكم بتنفيذ المهمة التالية: [وصف المهمة بالتفصيل]، وذلك خلال الفترة من [تاريخ البدء] وحتى [تاريخ الانتهاء].

يرجى الالتزام بالجدول الزمني المحدد ورفع تقرير شامل فور الانتهاء من المهمة.`,
    closing: "مع تمنياتنا لكم بالتوفيق والسداد،،،",
  },
  {
    id: "certificate",
    name: "شهادة إثبات عمل",
    recipient: "إلى من يهمه الأمر",
    subject: "شهادة تعريف وإثبات قيد بالعمل",
    body: `تشهد إدارة [اسم المؤسسة] بأن السيد / [اسم الموظف]، يعمل لدينا بوظيفة [المسمى الوظيفي] منذ تاريخ [تاريخ التعيين] وحتى تاريخه، وهو على رأس العمل ويؤدي مهامه بكل كفاءة والتزام.

وقد أُعطيت له هذه الشهادة بناءً على طلبه لتقديمها إلى [الجهة المقدمة إليها] دون أدنى مسؤولية مالية أو قانونية على الجهة.`,
    closing: "مع خالص التحية والتقدير،،،",
  },
];

function generateNextRefNumber(letters: SavedLetter[]): string {
  const year = new Date().getFullYear();
  const prefix = `ADM-${year}-`;
  let maxNum = 0;

  for (const letter of letters) {
    if (letter.ref_number && letter.ref_number.startsWith(prefix)) {
      const numPart = parseInt(letter.ref_number.replace(prefix, ""), 10);
      if (!isNaN(numPart) && numPart > maxNum) {
        maxNum = numPart;
      }
    }
  }

  const nextNum = Math.max(maxNum, letters.length) + 1;
  return `${prefix}${String(nextNum).padStart(3, "0")}`;
}

export default function OfficialLettersPage() {
  // حالات تسجيل الدخول
  const [user, setUser] = useState<User | null>(null);
  const [authLoading, setAuthLoading] = useState<boolean>(true);
  const [isSignUp, setIsSignUp] = useState<boolean>(false);
  const [email, setEmail] = useState<string>("");
  const [password, setPassword] = useState<string>("");
  const [authError, setAuthError] = useState<string>("");
  const [authMessage, setAuthMessage] = useState<string>("");
  const [authSubmitting, setAuthSubmitting] = useState<boolean>(false);

  // حالات الخطاب
  const [currentLetterId, setCurrentLetterId] = useState<string | null>(null);
  const [selectedId, setSelectedId] = useState<string>(TEMPLATES[0].id);
  const [orgName, setOrgName] = useState<string>("اسم المؤسسة / الشركة");
  const [department, setDepartment] = useState<string>("الإدارة العامة للشؤون الإدارية");
  const [logo, setLogo] = useState<string | null>(null);
  const [refNumber, setRefNumber] = useState<string>("ADM-2026-001");
  const [letterDate, setLetterDate] = useState<string>("");
  const [recipient, setRecipient] = useState<string>(TEMPLATES[0].recipient);
  const [subject, setSubject] = useState<string>(TEMPLATES[0].subject);
  const [body, setBody] = useState<string>(TEMPLATES[0].body);
  const [closing, setClosing] = useState<string>(TEMPLATES[0].closing);
  const [senderName, setSenderName] = useState<string>("اسم المُرسل");
  const [senderTitle, setSenderTitle] = useState<string>("المسمى الوظيفي");

  // حالات الأرشيف والأزرار
  const [savedLetters, setSavedLetters] = useState<SavedLetter[]>([]);
  const [showArchive, setShowArchive] = useState<boolean>(false);
  const [searchQuery, setSearchQuery] = useState<string>("");
  const [saving, setSaving] = useState<boolean>(false);
  const [saveMessage, setSaveMessage] = useState<string>("");
  const [defaultsSaved, setDefaultsSaved] = useState<boolean>(false);
  const [exportingWord, setExportingWord] = useState<boolean>(false);
  const [copied, setCopied] = useState<boolean>(false);

  useEffect(() => {
    const today = new Date().toISOString().split("T")[0];
    setLetterDate(today);
  }, []);

  // التحقق من حالة المستخدم الحالية
  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => {
      setUser(session?.user ?? null);
      setAuthLoading(false);
    });

    const {
      data: { subscription },
    } = supabase.auth.onAuthStateChange((_event, session) => {
      setUser(session?.user ?? null);
    });

    return () => subscription.unsubscribe();
  }, []);

  // تحميل بيانات المؤسسة والشعار المحفوظين للمستخدم
  useEffect(() => {
    if (!user) return;
    const savedProfile = localStorage.getItem(`org_profile_${user.id}`);
    if (savedProfile) {
      try {
        const parsed = JSON.parse(savedProfile);
        if (parsed.orgName) setOrgName(parsed.orgName);
        if (parsed.department) setDepartment(parsed.department);
        if (parsed.senderName) setSenderName(parsed.senderName);
        if (parsed.senderTitle) setSenderTitle(parsed.senderTitle);
        if (parsed.logo) setLogo(parsed.logo);
      } catch {
        // تجاهل خطأ القراءة
      }
    }
  }, [user]);

  // جلب أرشيف الخطابات الخاصة بالمستخدم
  const fetchLetters = useCallback(async () => {
    if (!user) return;
    const { data, error } = await supabase
      .from("letters")
      .select("*")
      .order("created_at", { ascending: false });

    if (!error && data) {
      const list = data as SavedLetter[];
      setSavedLetters(list);
      setCurrentLetterId((prevId) => {
        if (!prevId) {
          setRefNumber(generateNextRefNumber(list));
        }
        return prevId;
      });
    }
  }, [user]);

  useEffect(() => {
    if (user) {
      fetchLetters();
    } else {
      setSavedLetters([]);
      setLogo(null);
    }
  }, [user, fetchLetters]);

  // حفظ بيانات المؤسسة والشعار كإعدادات افتراضية
  const handleSaveOrgDefaults = () => {
    if (!user) return;
    localStorage.setItem(
      `org_profile_${user.id}`,
      JSON.stringify({
        orgName,
        department,
        senderName,
        senderTitle,
        logo,
      })
    );
    setDefaultsSaved(true);
    setTimeout(() => setDefaultsSaved(false), 2500);
  };

  // رفع شعار الشركة (صورة)
  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (file.size > 2 * 1024 * 1024) {
      alert("يرجى اختيار صورة بحجم أقل من 2 ميجابايت.");
      return;
    }

    const reader = new FileReader();
    reader.onload = () => {
      const result = reader.result as string;
      setLogo(result);
      if (user) {
        const existing = localStorage.getItem(`org_profile_${user.id}`);
        const parsed = existing ? JSON.parse(existing) : {};
        localStorage.setItem(
          `org_profile_${user.id}`,
          JSON.stringify({ ...parsed, logo: result })
        );
      }
    };
    reader.readAsDataURL(file);
  };

  const handleRemoveLogo = () => {
    setLogo(null);
    if (user) {
      const existing = localStorage.getItem(`org_profile_${user.id}`);
      if (existing) {
        const parsed = JSON.parse(existing);
        delete parsed.logo;
        localStorage.setItem(`org_profile_${user.id}`, JSON.stringify(parsed));
      }
    }
  };

  // دالة تسجيل الدخول أو إنشاء حساب
  const handleAuthSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setAuthError("");
    setAuthMessage("");
    setAuthSubmitting(true);

    try {
      if (isSignUp) {
        const { data, error } = await supabase.auth.signUp({
          email,
          password,
        });
        if (error) throw error;
        if (!data.session) {
          setAuthMessage(
            "تم إنشاء الحساب بنجاح! راجع بريدك الإلكتروني لتأكيد الحساب ثم سجّل الدخول."
          );
        }
      } else {
        const { error } = await supabase.auth.signInWithPassword({
          email,
          password,
        });
        if (error) throw error;
      }
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "حدث خطأ غير متوقع";
      if (msg.includes("Invalid login credentials")) {
        setAuthError("البريد الإلكتروني أو كلمة المرور غير صحيحة.");
      } else if (msg.includes("Password should be at least 6 characters")) {
        setAuthError("يجب أن تتكون كلمة المرور من 6 أحرف على الأقل.");
      } else if (msg.includes("User already registered")) {
        setAuthError("هذا البريد الإلكتروني مسجل بالفعل، جرّب تسجيل الدخول.");
      } else {
        setAuthError(msg);
      }
    } finally {
      setAuthSubmitting(false);
    }
  };

  const handleSignOut = async () => {
    await supabase.auth.signOut();
    setCurrentLetterId(null);
    setShowArchive(false);
  };

  // حفظ أو تحديث الخطاب في قاعدة البيانات
  const handleSaveLetter = async () => {
    if (!user) return;
    setSaving(true);
    setSaveMessage("");

    const payload = {
      user_id: user.id,
      org_name: orgName,
      department,
      ref_number: refNumber,
      letter_date: letterDate,
      recipient,
      subject,
      body,
      closing,
      sender_name: senderName,
      sender_title: senderTitle,
    };

    if (currentLetterId) {
      const { error } = await supabase
        .from("letters")
        .update(payload)
        .eq("id", currentLetterId);

      if (!error) {
        setSaveMessage("تم تحديث الخطاب ✓");
        await fetchLetters();
      } else {
        setSaveMessage("فشل التحديث");
      }
    } else {
      const { data, error } = await supabase
        .from("letters")
        .insert([payload])
        .select()
        .single();

      if (!error && data) {
        setCurrentLetterId(data.id);
        setSaveMessage("تم الحفظ في الأرشيف ✓");
        await fetchLetters();
      } else {
        setSaveMessage("فشل الحفظ");
      }
    }

    setSaving(false);
    setTimeout(() => setSaveMessage(""), 3000);
  };

  const handleLoadLetter = (letter: SavedLetter) => {
    setCurrentLetterId(letter.id);
    setOrgName(letter.org_name || "");
    setDepartment(letter.department || "");
    setRefNumber(letter.ref_number || "");
    setLetterDate(letter.letter_date || "");
    setRecipient(letter.recipient || "");
    setSubject(letter.subject || "");
    setBody(letter.body || "");
    setClosing(letter.closing || "");
    setSenderName(letter.sender_name || "");
    setSenderTitle(letter.sender_title || "");
    setShowArchive(false);
  };

  const handleDeleteLetter = async (id: string) => {
    const confirmed = window.confirm("هل أنت متأكد من حذف هذا الخطاب من الأرشيف؟");
    if (!confirmed) return;

    const { error } = await supabase.from("letters").delete().eq("id", id);
    if (!error) {
      if (currentLetterId === id) {
        setCurrentLetterId(null);
      }
      await fetchLetters();
    }
  };

  const handleNewLetter = () => {
    setCurrentLetterId(null);
    const defaultTemplate = TEMPLATES[0];
    setSelectedId(defaultTemplate.id);
    setRecipient(defaultTemplate.recipient);
    setSubject(defaultTemplate.subject);
    setBody(defaultTemplate.body);
    setClosing(defaultTemplate.closing);
    setLetterDate(new Date().toISOString().split("T")[0]);
    setRefNumber(generateNextRefNumber(savedLetters));
    setShowArchive(false);
  };

  const handleSelectTemplate = (template: LetterTemplate) => {
    setSelectedId(template.id);
    setRecipient(template.recipient);
    setSubject(template.subject);
    setBody(template.body);
    setClosing(template.closing);
  };

  const handlePrint = () => {
    window.print();
  };

  // تصدير الخطاب كملف Word (.docx)
  const handleExportWord = async () => {
    setExportingWord(true);
    try {
      const bodyParagraphs = body.split("\n").map(
        (line) =>
          new Paragraph({
            bidirectional: true,
            alignment: AlignmentType.BOTH,
            spacing: { after: 180, line: 360 },
            children: [
              new TextRun({
                text: line,
                size: 26,
                font: "Arial",
                rightToLeft: true,
              }),
            ],
          })
      );

      const doc = new Document({
        sections: [
          {
            properties: {},
            children: [
              // ترويسة المؤسسة
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.RIGHT,
                spacing: { after: 80 },
                children: [
                  new TextRun({
                    text: orgName,
                    bold: true,
                    size: 34,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.RIGHT,
                spacing: { after: 120 },
                children: [
                  new TextRun({
                    text: department,
                    size: 24,
                    color: "475569",
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              // التاريخ والرقم المرجعي مع خط فاصل
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.LEFT,
                spacing: { after: 300 },
                border: {
                  bottom: {
                    color: "1E293B",
                    space: 10,
                    style: BorderStyle.SINGLE,
                    size: 12,
                  },
                },
                children: [
                  new TextRun({
                    text: `التاريخ: ${letterDate}   |   الرقم المرجعي: ${refNumber}`,
                    size: 22,
                    bold: true,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              // المرسل إليه والتحية
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.RIGHT,
                spacing: { before: 200, after: 120 },
                children: [
                  new TextRun({
                    text: recipient,
                    bold: true,
                    size: 28,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.RIGHT,
                spacing: { after: 240 },
                children: [
                  new TextRun({
                    text: "تحية طيبة وبعد،،،",
                    size: 26,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              // الموضوع
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.RIGHT,
                spacing: { before: 120, after: 280 },
                children: [
                  new TextRun({
                    text: `الموضوع: ${subject}`,
                    bold: true,
                    size: 28,
                    underline: {},
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              // نص الخطاب
              ...bodyParagraphs,
              // عبارة الختام
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.CENTER,
                spacing: { before: 360, after: 360 },
                children: [
                  new TextRun({
                    text: closing,
                    bold: true,
                    size: 26,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              // التوقيع
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.LEFT,
                spacing: { after: 80 },
                children: [
                  new TextRun({
                    text: senderName,
                    bold: true,
                    size: 26,
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.LEFT,
                spacing: { after: 240 },
                children: [
                  new TextRun({
                    text: senderTitle,
                    size: 24,
                    color: "475569",
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
              new Paragraph({
                bidirectional: true,
                alignment: AlignmentType.LEFT,
                children: [
                  new TextRun({
                    text: "التوقيع: ...........................",
                    size: 22,
                    color: "64748B",
                    font: "Arial",
                    rightToLeft: true,
                  }),
                ],
              }),
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `${refNumber || "official-letter"}.docx`;
      link.click();
      URL.revokeObjectURL(url);
    } finally {
      setExportingWord(false);
    }
  };

  const handleCopy = async () => {
    const fullText = `${orgName} - ${department}
التاريخ: ${letterDate}
الرقم المرجعي: ${refNumber}

${recipient}
تحية طيبة وبعد،،،

الموضوع: ${subject}

${body}

${closing}

${senderName}
${senderTitle}`;

    await navigator.clipboard.writeText(fullText);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const filteredLetters = savedLetters.filter((item) => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return true;
    return (
      (item.subject || "").toLowerCase().includes(q) ||
      (item.recipient || "").toLowerCase().includes(q) ||
      (item.ref_number || "").toLowerCase().includes(q)
    );
  });

  // شاشة التحميل المبدئية
  if (authLoading) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-100">
        <p className="text-slate-600 font-semibold">جاري تحميل النظام...</p>
      </div>
    );
  }

  // شاشة تسجيل الدخول / إنشاء الحساب
  if (!user) {
    return (
      <div className="min-h-screen bg-slate-100 flex items-center justify-center p-4">
        <div className="w-full max-w-md bg-white rounded-2xl shadow-lg border border-slate-200 p-8 space-y-6">
          <div className="text-center space-y-2">
            <h1 className="text-2xl font-bold text-slate-900">
              نظام الخطابات الإدارية الرسمية
            </h1>
            <p className="text-sm text-slate-500">
              {isSignUp
                ? "أنشئ حساباً جديداً لحفظ خطاباتك وأرشيفك الخاص"
                : "سجّل الدخول للوصول إلى نماذجك وأرشيف خطاباتك"}
            </p>
          </div>

          <form onSubmit={handleAuthSubmit} className="space-y-4">
            <div>
              <label className="block text-sm font-semibold text-slate-700 mb-1">
                البريد الإلكتروني
              </label>
              <input
                type="email"
                required
                value={email}
                onChange={(e) => setEmail(e.target.value)}
                placeholder="name@example.com"
                dir="ltr"
                className="w-full rounded-lg border border-slate-300 px-3 py-2.5 text-sm text-left focus:border-blue-500 focus:outline-none"
              />
            </div>

            <div>
              <label className="block text-sm font-semibold text-slate-700 mb-1">
                كلمة المرور
              </label>
              <input
                type="password"
                required
                minLength={6}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="••••••••"
                dir="ltr"
                className="w-full rounded-lg border border-slate-300 px-3 py-2.5 text-sm text-left focus:border-blue-500 focus:outline-none"
              />
            </div>

            {authError && (
              <div className="p-3 rounded-lg bg-red-50 border border-red-200 text-red-700 text-sm">
                {authError}
              </div>
            )}

            {authMessage && (
              <div className="p-3 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm">
                {authMessage}
              </div>
            )}

            <button
              type="submit"
              disabled={authSubmitting}
              className="w-full py-2.5 rounded-lg bg-blue-600 hover:bg-blue-500 disabled:opacity-60 text-white font-bold text-sm transition cursor-pointer"
            >
              {authSubmitting
                ? "جاري المعالجة..."
                : isSignUp
                ? "إنشاء حساب جديد"
                : "تسجيل الدخول"}
            </button>
          </form>

          <div className="text-center pt-2 border-t border-slate-100">
            <button
              type="button"
              onClick={() => {
                setIsSignUp(!isSignUp);
                setAuthError("");
                setAuthMessage("");
              }}
              className="text-sm text-blue-600 hover:underline font-semibold cursor-pointer"
            >
              {isSignUp
                ? "لديك حساب بالفعل؟ سجّل الدخول"
                : "مستخدم جديد؟ أنشئ حساباً مجانياً"}
            </button>
          </div>
        </div>
      </div>
    );
  }

  // واجهة البرنامج بعد تسجيل الدخول
  return (
    <div className="min-h-screen bg-slate-100">
      {/* الشريط العلوي */}
      <header className="no-print bg-slate-900 text-white shadow-md">
        <div className="max-w-7xl mx-auto px-4 py-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <h1 className="text-xl font-bold">نظام كتابة الخطابات الإدارية الرسمية</h1>
            <p className="text-xs text-slate-300 mt-0.5">
              مرحباً بك: <span dir="ltr">{user.email}</span>
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleNewLetter}
              className="px-3 py-2 rounded-lg bg-slate-800 hover:bg-slate-700 border border-slate-700 text-sm font-semibold transition cursor-pointer"
            >
              + خطاب جديد
            </button>
            <button
              type="button"
              onClick={() => setShowArchive(!showArchive)}
              className={`px-3 py-2 rounded-lg text-sm font-semibold transition cursor-pointer ${
                showArchive
                  ? "bg-amber-500 text-slate-950"
                  : "bg-slate-700 hover:bg-slate-600 text-white"
              }`}
            >
              الأرشيف ({savedLetters.length})
            </button>
            <button
              type="button"
              onClick={handleSaveLetter}
              disabled={saving}
              className="px-4 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-60 text-sm font-semibold transition cursor-pointer"
            >
              {saving
                ? "جاري الحفظ..."
                : saveMessage
                ? saveMessage
                : currentLetterId
                ? "تحديث الخطاب"
                : "حفظ في الأرشيف"}
            </button>
            <button
              type="button"
              onClick={handleExportWord}
              disabled={exportingWord}
              className="px-3 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-60 text-sm font-semibold transition cursor-pointer"
            >
              {exportingWord ? "جاري التحميل..." : "تحميل Word"}
            </button>
            <button
              type="button"
              onClick={handleCopy}
              className="px-3 py-2 rounded-lg bg-slate-700 hover:bg-slate-600 text-sm font-semibold transition cursor-pointer"
            >
              {copied ? "تم النسخ ✓" : "نسخ"}
            </button>
            <button
              type="button"
              onClick={handlePrint}
              className="px-4 py-2 rounded-lg bg-blue-600 hover:bg-blue-500 text-sm font-semibold transition cursor-pointer"
            >
              طباعة / PDF
            </button>
            <button
              type="button"
              onClick={handleSignOut}
              className="px-3 py-2 rounded-lg bg-red-600/90 hover:bg-red-500 text-sm font-semibold transition cursor-pointer"
            >
              خروج
            </button>
          </div>
        </div>
      </header>

      {/* لوحة أرشيف الخطابات المحفوظة */}
      {showArchive && (
        <section className="no-print max-w-7xl mx-auto px-4 md:px-6 pt-6">
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 p-5 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <h2 className="text-lg font-bold text-slate-800">
                أرشيف خطاباتك المحفوظة ({savedLetters.length})
              </h2>
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="ابحث بالموضوع أو المُرسل إليه أو الرقم المرجعي..."
                className="w-full sm:w-80 rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
              />
            </div>

            {filteredLetters.length === 0 ? (
              <p className="text-sm text-slate-500 py-6 text-center">
                لا توجد خطابات محفوظة مطابقة حالياً. اضغط على &quot;حفظ في الأرشيف&quot; لحفظ خطابك الأول.
              </p>
            ) : (
              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3">
                {filteredLetters.map((item) => (
                  <div
                    key={item.id}
                    className={`p-4 rounded-xl border transition flex flex-col justify-between gap-3 ${
                      currentLetterId === item.id
                        ? "border-blue-500 bg-blue-50/50"
                        : "border-slate-200 bg-slate-50"
                    }`}
                  >
                    <div className="space-y-1">
                      <div className="flex items-center justify-between text-xs text-slate-500">
                        <span className="font-mono">{item.ref_number || "بدون رقم"}</span>
                        <span>{item.letter_date}</span>
                      </div>
                      <h3 className="font-bold text-slate-900 text-sm line-clamp-1">
                        {item.subject || "بدون موضوع"}
                      </h3>
                      <p className="text-xs text-slate-600 line-clamp-1">
                        إلى: {item.recipient}
                      </p>
                    </div>

                    <div className="flex items-center gap-2 pt-2 border-t border-slate-200">
                      <button
                        type="button"
                        onClick={() => handleLoadLetter(item)}
                        className="flex-1 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-xs font-semibold cursor-pointer"
                      >
                        فتح وتعديل
                      </button>
                      <button
                        type="button"
                        onClick={() => handleDeleteLetter(item.id)}
                        className="px-3 py-1.5 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 text-xs font-semibold cursor-pointer"
                      >
                        حذف
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </section>
      )}

      {/* المحتوى الرئيسي */}
      <main className="max-w-7xl mx-auto p-4 md:p-6 grid grid-cols-1 lg:grid-cols-12 gap-6">
        {/* لوحة التحكم والإدخال */}
        <section className="no-print lg:col-span-5 bg-white rounded-xl shadow-sm border border-slate-200 p-5 space-y-5 h-fit">
          {currentLetterId && (
            <div className="px-3 py-2 rounded-lg bg-blue-50 border border-blue-200 text-blue-800 text-xs font-semibold flex items-center justify-between">
              <span>أنت تعدّل حالياً خطاباً محفوظاً في الأرشيف</span>
              <button
                type="button"
                onClick={handleNewLetter}
                className="underline cursor-pointer"
              >
                إنشاء جديد
              </button>
            </div>
          )}

          {/* اختيار النموذج */}
          <div>
            <label className="block text-sm font-bold text-slate-700 mb-2">
              1. اختر النموذج الجاهز
            </label>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {TEMPLATES.map((template) => (
                <button
                  key={template.id}
                  type="button"
                  onClick={() => handleSelectTemplate(template)}
                  className={`text-right px-3 py-2.5 rounded-lg border text-sm font-semibold transition cursor-pointer ${
                    selectedId === template.id
                      ? "bg-blue-50 border-blue-600 text-blue-800"
                      : "bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100"
                  }`}
                >
                  {template.name}
                </button>
              ))}
            </div>
          </div>

          <hr className="border-slate-200" />

          {/* بيانات الترويسة والشعار */}
          <div className="space-y-3">
            <div className="flex items-center justify-between">
              <h2 className="text-sm font-bold text-slate-700">2. بيانات الجهة والترويسة</h2>
              <button
                type="button"
                onClick={handleSaveOrgDefaults}
                className="text-xs px-2.5 py-1 rounded-md bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold cursor-pointer"
              >
                {defaultsSaved ? "تم الحفظ كافتراضي ✓" : "حفظ كبيانات افتراضية"}
              </button>
            </div>

            {/* رفع الشعار */}
            <div className="p-3 rounded-lg bg-slate-50 border border-dashed border-slate-300 flex items-center justify-between gap-3">
              <div className="flex items-center gap-3">
                {logo ? (
                  <img
                    src={logo}
                    alt="شعار المؤسسة"
                    className="w-12 h-12 object-contain rounded border border-slate-200 bg-white p-1"
                  />
                ) : (
                  <div className="w-12 h-12 rounded bg-slate-200 flex items-center justify-center text-xs text-slate-500">
                    شعار
                  </div>
                )}
                <div>
                  <p className="text-xs font-bold text-slate-700">شعار المؤسسة (Logo)</p>
                  <p className="text-[11px] text-slate-500">PNG أو JPG (بحد أقصى 2MB)</p>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <label className="px-3 py-1.5 rounded-lg bg-blue-600 hover:bg-blue-500 text-white text-xs font-semibold cursor-pointer">
                  رفع شعار
                  <input
                    type="file"
                    accept="image/*"
                    onChange={handleLogoUpload}
                    className="hidden"
                  />
                </label>
                {logo && (
                  <button
                    type="button"
                    onClick={handleRemoveLogo}
                    className="px-2 py-1.5 rounded-lg bg-red-100 hover:bg-red-200 text-red-700 text-xs font-semibold cursor-pointer"
                  >
                    حذف
                  </button>
                )}
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs text-slate-600 mb-1">اسم المؤسسة / الشركة</label>
                <input
                  type="text"
                  value={orgName}
                  onChange={(e) => setOrgName(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs text-slate-600 mb-1">الإدارة / القسم</label>
                <input
                  type="text"
                  value={department}
                  onChange={(e) => setDepartment(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs text-slate-600 mb-1">الرقم المرجعي (تلقائي)</label>
                <input
                  type="text"
                  value={refNumber}
                  onChange={(e) => setRefNumber(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm font-mono focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs text-slate-600 mb-1">التاريخ</label>
                <input
                  type="date"
                  value={letterDate}
                  onChange={(e) => setLetterDate(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
                />
              </div>
            </div>
          </div>

          <hr className="border-slate-200" />

          {/* محتوى الخطاب */}
          <div className="space-y-3">
            <h2 className="text-sm font-bold text-slate-700">3. تفاصيل ومحتوى الخطاب</h2>
            <div>
              <label className="block text-xs text-slate-600 mb-1">المُرسل إليه</label>
              <input
                type="text"
                value={recipient}
                onChange={(e) => setRecipient(e.target.value)}
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs text-slate-600 mb-1">موضوع الخطاب</label>
              <input
                type="text"
                value={subject}
                onChange={(e) => setSubject(e.target.value)}
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs text-slate-600 mb-1">نص الخطاب</label>
              <textarea
                rows={6}
                value={body}
                onChange={(e) => setBody(e.target.value)}
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm leading-relaxed focus:border-blue-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs text-slate-600 mb-1">عبارة الختام</label>
              <input
                type="text"
                value={closing}
                onChange={(e) => setClosing(e.target.value)}
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
              />
            </div>
          </div>

          <hr className="border-slate-200" />

          {/* بيانات التوقيع */}
          <div className="space-y-3">
            <h2 className="text-sm font-bold text-slate-700">4. بيانات المُرسل والتوقيع</h2>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-xs text-slate-600 mb-1">اسم المُرسل</label>
                <input
                  type="text"
                  value={senderName}
                  onChange={(e) => setSenderName(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-xs text-slate-600 mb-1">المسمى الوظيفي</label>
                <input
                  type="text"
                  value={senderTitle}
                  onChange={(e) => setSenderTitle(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-blue-500 focus:outline-none"
                />
              </div>
            </div>
          </div>
        </section>

        {/* معاينة الخطاب الرسمي (A4) */}
        <section className="lg:col-span-7 flex justify-center">
          <article className="print-area w-full bg-white shadow-lg border border-slate-200 rounded-xl p-8 md:p-12 min-h-[840px] flex flex-col justify-between">
            <div>
              {/* الترويسة الرسمية */}
              <div className="flex items-center justify-between gap-4 border-b-2 border-slate-800 pb-5 mb-8">
                <div className="flex items-center gap-4">
                  {logo && (
                    <img
                      src={logo}
                      alt="شعار المؤسسة"
                      className="w-16 h-16 object-contain"
                    />
                  )}
                  <div>
                    <h2 className="text-xl font-bold text-slate-900">{orgName}</h2>
                    <p className="text-sm text-slate-600 mt-1">{department}</p>
                  </div>
                </div>
                <div className="text-left text-sm text-slate-700 space-y-1 shrink-0">
                  <p>
                    <span className="font-bold">التاريخ:</span> {letterDate}
                  </p>
                  <p>
                    <span className="font-bold">الرقم المرجعي:</span> {refNumber}
                  </p>
                </div>
              </div>

              {/* التحية */}
              <div className="mb-6 space-y-2">
                <p className="text-base font-bold text-slate-900">{recipient}</p>
                <p className="text-base text-slate-800">تحية طيبة وبعد،،،</p>
              </div>

              {/* الموضوع */}
              <div className="my-6 py-2.5 px-4 bg-slate-50 border-r-4 border-slate-800">
                <p className="text-base font-bold text-slate-900">
                  الموضوع: {subject}
                </p>
              </div>

              {/* نص الخطاب */}
              <div className="text-base text-slate-800 leading-9 whitespace-pre-line text-justify my-8">
                {body}
              </div>

              {/* الختام */}
              <p className="text-center font-semibold text-slate-900 mt-10">
                {closing}
              </p>

              {/* منطقة التوقيع */}
              <div className="flex justify-end mt-12">
                <div className="text-center min-w-[200px] space-y-2">
                  <p className="font-bold text-slate-900">{senderName}</p>
                  <p className="text-sm text-slate-600">{senderTitle}</p>
                  <div className="pt-8 border-b border-dashed border-slate-400 w-40 mx-auto" />
                  <p className="text-xs text-slate-500">التوقيع</p>
                </div>
              </div>
            </div>

            {/* تذييل الصفحة */}
            <footer className="mt-12 pt-4 border-t border-slate-200 flex items-center justify-between text-xs text-slate-500">
              <span>{orgName}</span>
              <span>وثيقة إدارية رسمية</span>
            </footer>
          </article>
        </section>
      </main>
    </div>
  );
}