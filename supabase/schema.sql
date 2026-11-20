create table if not exists public.sheets (
  name text primary key,
  data jsonb not null default '[]'::jsonb,
  ver bigint not null default 1,
  updated_at timestamptz not null default now()
);
alter table public.sheets enable row level security;
revoke all on public.sheets from anon, authenticated;
insert into storage.buckets (id, name, public) values ('files', 'files', false) on conflict (id) do nothing;
update public.sheets set data = (data #>> '{}')::jsonb, ver = ver + 1 where jsonb_typeof(data) = 'string';
select name, ver, jsonb_typeof(data) as t, case when jsonb_typeof(data) = 'array' then jsonb_array_length(data) end as rows from public.sheets order by name;
select (select count(*) from public.sheets s, jsonb_array_elements(s.data) e where s.name = '__push') as devices,
       (select jsonb_agg(jsonb_build_array(e->1, e->2, left(e->>3, 120), to_timestamp((e->>4)::bigint / 1000))) from (select e from public.sheets s, jsonb_array_elements(s.data) e where s.name = '__pushlog' order by (e->>4)::bigint desc limit 8) x) as pushlog;
select (select jsonb_agg(jsonb_build_array(e->0, left(e->>1, 40))) from public.sheets s, jsonb_array_elements(s.data) e where s.name = '__push') as subs,
       (select jsonb_agg(x) from (select jsonb_build_array(e->>0, e->1, e->>2, e->>3, e->>12) x from public.sheets s, jsonb_array_elements(s.data) e where s.name = 'Хүсэлт' order by e->>0 desc limit 6) q) as lastreq;

-- Ахлагч нарт орой 18:00 (UTC 10:00) ирцийн сануулга. Алдаа гарвал суулгалтыг зогсоохгүй.
do $do$
begin
  create extension if not exists pg_cron with schema pg_catalog;
  create extension if not exists pg_net with schema extensions;
  perform cron.schedule('crew-remind', '0 10 * * *', $job$ select net.http_post(url := 'https://idvxeqblgerfdkdnktab.supabase.co/functions/v1/api?forceFunctionRegion=ap-south-1', body := '{"action":"__crewRemind"}'::jsonb, headers := '{"Content-Type":"application/json"}'::jsonb) $job$);
  raise notice 'crew-remind cron ok';
exception when others then raise notice 'crew-remind cron: %', sqlerrm;
end
$do$;
select (select extversion from pg_extension where extname = 'pg_cron') as pg_cron, (select extversion from pg_extension where extname = 'pg_net') as pg_net;
