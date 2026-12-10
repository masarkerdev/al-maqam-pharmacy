# আল মাক্বাম ফার্মেসী

আল মাক্বাম ফাউন্ডেশন পরিচালিত ফার্মেসীর জন্য ওয়েবভিত্তিক ম্যানেজমেন্ট টুল।

## ফিচার

- **বিক্রয়:** ওষুধ খুঁজে কার্টে যোগ, ছাড়/গ্রহণ/ফেরতের হিসাব, বাংলা ক্যাশ মেমো (৮০mm প্রিন্টার উপযোগী)
- **স্টক ও মেয়াদ:** ব্যাচভিত্তিক মজুদ; কম স্টক, ৩ মাসে মেয়াদ শেষ ও মেয়াদোত্তীর্ণ ব্যাচের সতর্কতা; বিক্রয়ে আগে-মেয়াদ-শেষ ব্যাচ আগে কাটে
- **ক্রয়:** সাপ্লায়ার, ব্যাচ, মেয়াদ ও ক্রয় দরসহ এন্ট্রি — স্টক নিজে থেকে বাড়ে
- **সাপ্লায়ার:** মোট ক্রয়, পরিশোধ ও বকেয়া; পরে পরিশোধের এন্ট্রি
- **রিপোর্ট:** দৈনিক ও মাসিক বিক্রয়, ক্রয়, খরচ, নিট লাভ; দিনভিত্তিক চার্ট; সর্বাধিক বিক্রিত ওষুধ

## ফাইল

| ফাইল | কাজ |
|---|---|
| `index.html` | পুরো অ্যাপ (HTML + CSS + JS, কোনো বিল্ড লাগে না) |
| `config.js` | Supabase URL ও anon key |
| `supabase/schema.sql` | ডাটাবেস টেবিল, নিরাপত্তা নীতি ও রিয়েলটাইম |

## ডেটা কোথায় থাকে

| অবস্থা | ডেটা |
|---|---|
| `config.js` খালি | ব্রাউজারের localStorage-এ — শুধু ওই কম্পিউটারে |
| `config.js`-এ Supabase তথ্য দেওয়া | Supabase-এ — লগইন লাগবে, সব ডিভাইসে একই ডেটা |

## ধাপ ১ — GitHub-এ রাখা

```bash
cd al-maqam-pharmacy
git init
git add .
git commit -m "আল মাক্বাম ফার্মেসী: প্রথম সংস্করণ"
git remote add origin https://github.com/masarkerdev/al-maqam-pharmacy.git
git branch -M main
git push -u origin main
```

(আগে GitHub-এ `al-maqam-pharmacy` নামে একটি খালি রিপো তৈরি করে নিন — README ছাড়া।)

## ধাপ ২ — Supabase সেটআপ

1. [supabase.com](https://supabase.com)-এ নতুন প্রজেক্ট তৈরি করুন
2. **SQL Editor** → `supabase/schema.sql`-এর পুরোটা পেস্ট করে **Run**
3. **Authentication → Users → Add user** দিয়ে স্টাফদের ইমেইল ও পাসওয়ার্ড তৈরি করুন
   (Authentication → Providers-এ "Allow new users to sign up" বন্ধ রাখুন, যেন বাইরের কেউ অ্যাকাউন্ট খুলতে না পারে)
4. **Project Settings → API** থেকে `Project URL` ও `anon public` key কপি করে `config.js`-এ বসান
5. commit ও push করুন

## ধাপ ৩ — Vercel-এ প্রকাশ

1. [vercel.com](https://vercel.com) → **Add New → Project** → GitHub রিপো `al-maqam-pharmacy` বাছুন
2. Framework Preset: **Other**, Build Command ও Output Directory খালি রাখুন → **Deploy**
3. এরপর প্রতিবার `git push` করলে সাইট নিজে থেকে হালনাগাদ হবে

## পুরোনো ডেটা আনা

আগে Claude-এ চালানো টুলের ডেটা আলাদা জায়গায় আছে; তা Supabase-এ স্থানান্তর করতে হলে আলাদা করে এক্সপোর্ট-ইমপোর্ট করতে হবে।
