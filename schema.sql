-- e-Bilik: skema Supabase. Jalankan SEKALI dalam SQL Editor pada projek baharu.
create extension if not exists btree_gist;

create table public.profiles (
  id uuid primary key references auth.users(id) on delete cascade,
  email text not null,
  name text not null,
  dept text not null default '',
  role text not null default 'user' check (role in ('user','admin','super_admin')),
  status text not null default 'pending' check (status in ('pending','active','inactive')),
  created_at timestamptz not null default now()
);

create table public.rooms (
  id uuid primary key default gen_random_uuid(),
  name text not null check (length(trim(name)) between 1 and 100),
  location text not null check (length(location) <= 100),
  capacity int not null check (capacity between 2 and 200),
  facilities text[] not null default '{}',
  status text not null default 'active' check (status in ('active','maintenance'))
);

create table public.bookings (
  id uuid primary key default gen_random_uuid(),
  room_id uuid not null references public.rooms(id) on delete restrict,
  user_id uuid references public.profiles(id) on delete set null,
  date date not null,
  start_time time not null,
  end_time time not null,
  title text not null check (length(trim(title)) between 1 and 150),
  organizer text not null check (length(trim(organizer)) between 1 and 100),
  dept text not null check (length(dept) <= 100),
  attendees int not null check (attendees >= 1),
  notes text not null default '' check (length(notes) <= 500),
  status text not null default 'pending' check (status in ('pending','confirmed','rejected')),
  created_at timestamptz not null default now(),
  check (end_time > start_time and start_time >= '08:00' and end_time <= '18:00'),
  -- Pangkalan data sendiri menolak pertindihan, walaupun dua orang menempah serentak
  constraint no_overlap exclude using gist (
    room_id with =, tsrange(date + start_time, date + end_time) with &&
  ) where (status <> 'rejected')
);

create table public.audit_log (
  id bigint generated always as identity primary key,
  "timestamp" timestamptz not null default now(),
  actor text not null,
  action text not null,
  booking_id text not null default '-',
  detail text not null default ''
);

create function public.is_active() returns boolean language sql stable security definer set search_path = public as
$$ select exists(select 1 from profiles where id = auth.uid() and status = 'active') $$;

create function public.is_admin() returns boolean language sql stable security definer set search_path = public as
$$ select exists(select 1 from profiles where id = auth.uid() and status = 'active' and role in ('admin','super_admin')) $$;

-- Pendaftaran baharu sentiasa 'user' dan 'pending'; peranan tidak diambil daripada pelayar
create function public.handle_new_user() returns trigger language plpgsql security definer set search_path = public as $$
begin
  insert into profiles (id, email, name, dept) values (
    new.id, new.email,
    left(coalesce(nullif(trim(new.raw_user_meta_data->>'name'), ''), new.email), 100),
    left(coalesce(new.raw_user_meta_data->>'dept', ''), 100));
  return new;
end $$;
create trigger on_auth_user_created after insert on auth.users for each row execute function public.handle_new_user();

create function public.check_booking() returns trigger language plpgsql security definer set search_path = public as $$
declare r rooms;
begin
  select * into r from rooms where id = new.room_id for share;
  if r.status is distinct from 'active' then raise exception 'Bilik tidak tersedia.'; end if;
  if new.attendees > r.capacity then raise exception 'Melebihi kapasiti bilik (% orang).', r.capacity; end if;
  if new.date + new.start_time < (now() at time zone 'Asia/Kuala_Lumpur') then
    raise exception 'Masa yang dipilih telah berlalu.';
  end if;
  new.user_id := auth.uid();
  new.status := case when is_admin() then 'confirmed' else 'pending' end;
  new.created_at := now();
  return new;
end $$;
create trigger check_booking before insert on public.bookings for each row execute function public.check_booking();

create function public.write_audit() returns trigger language plpgsql security definer set search_path = public as $$
declare who text; act text; rec jsonb; bid text := '-'; info text;
begin
  select name || ' (' || email || ')' into who from profiles where id = auth.uid();
  rec := to_jsonb(case when tg_op = 'DELETE' then old else new end);
  if tg_table_name = 'bookings' then
    bid := rec->>'id';
    act := case when tg_op = 'INSERT' then 'CREATE_BOOKING' when tg_op = 'DELETE' then 'DELETE_BOOKING'
                when rec->>'status' = 'confirmed' then 'APPROVE_BOOKING' else 'REJECT_BOOKING' end;
    info := format('%s pada %s (%s - %s), status: %s', rec->>'title', rec->>'date', rec->>'start_time', rec->>'end_time', rec->>'status');
  elsif tg_table_name = 'rooms' then
    act := case tg_op when 'INSERT' then 'ADD_ROOM' when 'DELETE' then 'DELETE_ROOM' else 'UPDATE_ROOM' end;
    info := format('%s, status: %s', rec->>'name', rec->>'status');
  else
    act := case tg_op when 'INSERT' then 'ADD_USER' when 'DELETE' then 'DELETE_USER' else 'UPDATE_USER' end;
    info := format('%s, peranan: %s, status: %s', rec->>'email', rec->>'role', rec->>'status');
  end if;
  insert into audit_log (actor, action, booking_id, detail) values (coalesce(who, 'Sistem'), act, bid, info);
  return null;
end $$;
create trigger audit_bookings after insert or update or delete on public.bookings for each row execute function public.write_audit();
create trigger audit_rooms after insert or update or delete on public.rooms for each row execute function public.write_audit();
create trigger audit_profiles after insert or update or delete on public.profiles for each row execute function public.write_audit();

-- Jadual: pengguna biasa hanya nampak slot orang lain sebagai "Ditempah"
create function public.get_bookings() returns table (
  id uuid, room_id uuid, date date, start_time time, end_time time, title text, organizer text,
  dept text, attendees int, notes text, status text, mine boolean)
language sql stable security definer set search_path = public as $$
  select b.id, b.room_id, b.date, b.start_time, b.end_time,
    case when v then b.title else 'Ditempah' end,
    case when v then b.organizer else '-' end,
    case when v then b.dept else '-' end,
    case when v then b.attendees end,
    case when v then b.notes else '' end,
    b.status, coalesce(b.user_id = auth.uid(), false)
  from bookings b
  cross join lateral (select coalesce(b.user_id = auth.uid(), false) or is_admin() as v) x
  where is_active() and (b.status <> 'rejected' or x.v)
$$;

create function public.set_booking_status(p_id uuid, p_status text) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not is_admin() then raise exception 'Akses ditolak.'; end if;
  if p_status not in ('confirmed','rejected') then raise exception 'Status tidak sah.'; end if;
  update bookings set status = p_status where id = p_id;
  if not found then raise exception 'Tempahan tidak ditemui.'; end if;
end $$;

create function public.cancel_my_booking(p_id uuid) returns void
language plpgsql security definer set search_path = public as $$
begin
  if not is_active() then raise exception 'Akses ditolak.'; end if;
  update bookings set status = 'rejected'
   where id = p_id and user_id = auth.uid() and status <> 'rejected'
     and date + start_time > (now() at time zone 'Asia/Kuala_Lumpur');
  if not found then raise exception 'Tempahan ini tidak boleh dibatalkan.'; end if;
end $$;

-- Admin meluluskan pengguna biasa; hanya Super Admin boleh ubah peranan atau akaun admin
create function public.set_account(p_id uuid, p_role text, p_status text) returns void
language plpgsql security definer set search_path = public as $$
declare me profiles; target profiles;
begin
  select * into me from profiles where id = auth.uid();
  select * into target from profiles where id = p_id;
  if not is_admin() or target.id is null or target.id = me.id then raise exception 'Akses ditolak.'; end if;
  if me.role <> 'super_admin' and (target.role <> 'user' or p_role <> 'user') then
    raise exception 'Hanya Super Admin boleh mengurus akaun pentadbir.';
  end if;
  update profiles set role = p_role, status = p_status where id = p_id;
end $$;

alter table public.profiles enable row level security;
alter table public.rooms enable row level security;
alter table public.bookings enable row level security;
alter table public.audit_log enable row level security;

create policy profiles_read on public.profiles for select to authenticated using (id = auth.uid() or public.is_admin());
create policy rooms_read on public.rooms for select to authenticated using (public.is_active());
create policy rooms_admin on public.rooms for all to authenticated using (public.is_admin()) with check (public.is_admin());
create policy bookings_read on public.bookings for select to authenticated using (public.is_admin() or (public.is_active() and user_id = auth.uid()));
create policy bookings_insert on public.bookings for insert to authenticated with check (public.is_active() and user_id = auth.uid());
create policy bookings_delete on public.bookings for delete to authenticated using (public.is_admin());
create policy audit_read on public.audit_log for select to authenticated using (public.is_admin());

revoke all on public.profiles, public.rooms, public.bookings, public.audit_log from anon, authenticated;
grant select on public.profiles, public.audit_log to authenticated;
grant select, insert, update, delete on public.rooms to authenticated;
grant select, delete on public.bookings to authenticated;
grant insert (room_id, date, start_time, end_time, title, organizer, dept, attendees, notes) on public.bookings to authenticated;

revoke execute on all functions in schema public from public, anon;
grant execute on function public.is_active(), public.is_admin(), public.get_bookings(),
  public.set_booking_status(uuid,text), public.cancel_my_booking(uuid), public.set_account(uuid,text,text) to authenticated;

insert into public.rooms (name, location, capacity, facilities, status) values
 ('Bilik Mesyuarat Utama (Merdeka)','Aras 3, Blok A',20,'{Projektor 4K,Sidang Video,Wi-Fi,Sistem Audio}','active'),
 ('Bilik Perbincangan Melati','Aras 2, Blok A',8,array['TV Pintar 65"','Papan Putih','Wi-Fi'],'active'),
 ('Bilik Eksekutif Kenanga','Aras 5, Blok B',12,'{Projektor,Sidang Video,Mesin Kopi,Wi-Fi}','active'),
 ('Bilik Latihan & Seminar Rafflesia','Aras 1, Blok C',35,'{Dual Projektor,Mikrofon Tanpa Wayar,Papan Putih,Wi-Fi}','active'),
 ('Bilik Kreatif Teratai','Aras 2, Blok B',6,'{Papan Putih Magnetik,Wi-Fi}','maintenance');
