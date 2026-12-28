-- FamilySouq Online — 33_usage_meter.sql (additive, read-only functions; server 86)
-- «📊 الاستهلاك» in the owner's program: sizes and counts only (no customer data), and the list of old large small-copies to remake at 360 px.
-- Called only by the Google server (service_role). Nothing existing is changed or removed.
create or replace function public.bridge_usage(p jsonb default '{}'::jsonb)
returns jsonb language sql stable security definer set search_path to ''
as $$
  select jsonb_build_object('ok', true,
    'db', pg_catalog.pg_database_size(current_database()),
    'buckets', coalesce((select jsonb_object_agg(b.bucket_id, jsonb_build_object('n', b.n, 'bytes', b.bytes)) from (
        select o.bucket_id, count(*) n, coalesce(sum((o.metadata->>'size')::bigint),0) bytes from storage.objects o group by o.bucket_id) b), '{}'::jsonb),
    'thumbs', (select jsonb_build_object('n', count(*), 'bytes', coalesce(sum((o.metadata->>'size')::bigint),0), 'big', count(*) filter (where (o.metadata->>'size')::bigint > 30720))
        from storage.objects o where o.bucket_id = 'product-public' and o.name like '%\_t.jpg'),
    'counts', jsonb_build_object('sellers', (select count(*) from public.sellers), 'products', (select count(*) from public.products),
        'customers', (select count(*) from public.customers), 'orders', (select count(*) from public.orders)),
    'visits', jsonb_build_object(
        'month', (select count(*) from public.vis_sessions s where s.started_at >= date_trunc('month', now())),
        'month_new', (select count(*) from public.vis_sessions s where s.started_at >= date_trunc('month', now()) and s.is_new),
        'today', (select count(*) from public.vis_sessions s where s.started_at >= date_trunc('day', now() at time zone 'Asia/Muscat') at time zone 'Asia/Muscat')),
    'sellers', coalesce((select jsonb_agg(x order by x.used desc) from (
        select s.display_name name, private.seller_used_bytes(s.id) used, private.seller_quota_bytes(s.id) quota
          from public.sellers s where s.legacy_id is not null and s.legacy_id <> '__house__') x where x.used > 0), '[]'::jsonb),
    'at', now());
$$;
revoke all on function public.bridge_usage(jsonb) from public, anon, authenticated;
grant execute on function public.bridge_usage(jsonb) to service_role;

create or replace function public.bridge_big_thumbs(p jsonb default '{}'::jsonb)
returns jsonb language sql stable security definer set search_path to ''
as $$
  with t as (select o.name, (o.metadata->>'size')::bigint sz, left(o.name, length(o.name) - 6) base
               from storage.objects o where o.bucket_id = 'product-public' and o.name like '%\_t.jpg'
                 and (o.metadata->>'size')::bigint > greatest(coalesce((p->>'over')::bigint, 30720), 10240))
  select jsonb_build_object('ok', true, 'n', (select count(*) from t),
    'l', coalesce((select jsonb_agg(jsonb_build_object('path', f.name, 'tsize', f.sz)) from (
        select distinct on (t.name) o.name, t.sz from t join storage.objects o on o.bucket_id = 'product-public'
          and o.name in (t.base || '.jpg', t.base || '.jpeg', t.base || '.webp', t.base || '.png', t.base || '.gif')
        order by t.name, o.name limit least(greatest(coalesce((p->>'lim')::int, 60), 1), 200)) f), '[]'::jsonb));
$$;
revoke all on function public.bridge_big_thumbs(jsonb) from public, anon, authenticated;
grant execute on function public.bridge_big_thumbs(jsonb) to service_role;
