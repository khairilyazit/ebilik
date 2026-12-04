# e-Bilik dengan Supabase

Tempahan Bilik Mesyuarat PKD Papar

## Pemasangan
1. Cipta projek baharu di supabase.com (pilih kawasan Singapore).
2. SQL Editor: tampal seluruh `schema.sql` dan Run (sekali sahaja).
3. Project Settings > API: salin Project URL dan kunci `anon` ke `SUPABASE_URL` dan `SUPABASE_ANON_KEY` dalam `index.html`. Jangan guna kunci `service_role`.
4. Hos `index.html` pada hos statik HTTPS (contoh: Netlify, Cloudflare Pages).
5. Authentication > URL Configuration: tetapkan Site URL dan Redirect URL kepada alamat tersebut.
6. Authentication > Sign In / Providers > Email: **matikan "Confirm email"**. Biarkan pendaftaran (sign up) dibenarkan dan tetapkan panjang kata laluan minimum 8.
7. SMTP sendiri hanya perlu jika anda mahu "Lupa kata laluan" berfungsi untuk pengguna.
8. Daftar akaun anda dalam aplikasi, kemudian jalankan dalam SQL Editor:

       update public.profiles set role = 'super_admin', status = 'active' where email = 'anda@contoh.com';

## Peraturan
- Sesiapa boleh mendaftar; akaun perlu diluluskan pentadbir (Dashboard > User > Luluskan).
- Pengguna biasa nampak tempahan orang lain sebagai "Ditempah" sahaja.
- Hanya Super Admin boleh melantik atau mengubah pentadbir.
- Padam akaun terus: Supabase > Authentication > Users.

## Tanpa pengesahan e-mel
- Admin: Dashboard > User > Tambah User. Akaun terus aktif; beri kata laluan sementara dan minta pengguna menukarnya.
- Daftar sendiri masih perlu diluluskan admin. E-mel tidak disahkan, jadi pastikan anda kenal pemohon sebelum meluluskan.
- Reset kata laluan tanpa SMTP (SQL Editor):

       update auth.users set encrypted_password = extensions.crypt('KataLaluanBaharu', extensions.gen_salt('bf'))
       where email = 'pengguna@contoh.com';

## Sistem lama
- Arkibkan deployment Apps Script (Deploy > Manage deployments > Archive).
- Data dalam Google Sheet tidak dipindahkan. Kata laluan lama dianggap sudah terdedah.
