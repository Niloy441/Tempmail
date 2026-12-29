# BartaDrop — Render Free Hosting Guide

এই প্রজেক্টটি **Render.com এর $0 Free Web Service**-এ সরাসরি চালানোর জন্য প্রস্তুত করা হয়েছে।

## ডিপ্লয় করার ধাপ

1. **GitHub-এ আপলোড করুন**: এই অ্যাপের সব ফাইল একটি GitHub রিপোজিটরিতে Push করুন।
2. **Render-এ যুক্ত করুন**: [render.com](https://render.com) এ লগইন করে **New + → Blueprint** নির্বাচন করুন (অথবা **Web Service → Connect GitHub repo**)।
3. **`render.yaml` অটো-ডিটেক্ট হবে** (অথবা ম্যানুয়ালি নিচের মানগুলো দিন):
   - **Runtime**: `Node`
   - **Plan**: `Free`
   - **Build Command**: `npm install --include=dev --legacy-peer-deps && npm run build`
   - **Start Command**: `npm run start:render`
   - **Health Check Path**: `/api/health`
4. **Environment Variables** (Render Dashboard → Environment):
   - `NODE_VERSION` = `22.14.0`
   - `NODE_ENV` = `production`
   - `ADMIN_PASSWORD` = আপনার পছন্দের অ্যাডমিন পাসওয়ার্ড (কমপক্ষে ৮ অক্ষর — `/niloy` প্যানেলের জন্য)
   - `APP_URL` = *(ঐচ্ছিক; Render নিজেই `RENDER_EXTERNAL_URL` সেট করে তাই Cloudflare Webhook URL অটো কাজ করবে)*
5. **Deploy** চাপুন। ২–৩ মিনিটের মধ্যে `https://<your-app>.onrender.com` লিংক চালু হয়ে যাবে — Google লগইন ছাড়াই যে কেউ খুলতে পারবে!

## Free প্ল্যানের বাস্তব সীমাবদ্ধতা (জেনে রাখা ভালো)

- Render Free সার্ভিস ~১৫ মিনিট কোনো ভিজিটর না থাকলে স্লিপ মোডে যায়; পরের ভিজিটে চালু হতে ৩০–৫০ সেকেন্ড লাগে।
- Free প্ল্যানের ফাইলসিস্টেম স্থায়ী নয়, তাই সার্ভার রিস্টার্ট/রিডিপ্লয় হলে লোকাল SQLite ডাটাবেস (`data/bartadrop.sqlite`) রিসেট হয়ে যায়। **`ADMIN_PASSWORD`** Render Environment-এ সেট করে রাখলে অ্যাডমিন পাসওয়ার্ড কখনোই হারাবে না।
- ভবিষ্যতে পেইড ডিস্ক বা VPS নিলে `DATABASE_PATH=/var/data/bartadrop.sqlite` সেট করলেই ডাটা স্থায়ী থাকবে।
