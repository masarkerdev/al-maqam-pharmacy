// Supabase সংযোগের তথ্য।
// খালি রাখলে টুলটি ব্রাউজারের localStorage-এ ডেটা রাখবে (শুধু ওই কম্পিউটারে)।
// Supabase প্রজেক্ট বানানোর পর Project Settings → API থেকে মান দুটি বসান।
// anon key প্রকাশ্য কী — এটা কোডে রাখা নিরাপদ, কারণ ডেটা RLS ও লগইন দিয়ে সুরক্ষিত।
window.PHARMACY_CONFIG = {
  supabaseUrl: "",      // যেমন: "https://abcdxyz.supabase.co"
  supabaseAnonKey: ""   // যেমন: "eyJhbGciOi..."
};
