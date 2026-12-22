-- Feuilles Google des projets -> site.
-- À coller dans Supabase > SQL Editor, après avoir remplacé COLLE_TON_SECRET_ICI
-- par la valeur de SHEET_SECRET (script Google > Paramètres du projet > Propriétés du script).
-- Ne remets JAMAIS le vrai secret dans ce fichier : le dépôt est public.

create table if not exists public.sheet_secret (id int primary key default 1 check (id = 1), secret text not null);
alter table public.sheet_secret enable row level security;          -- aucune règle = illisible depuis le site
revoke all on public.sheet_secret from anon, authenticated;
insert into public.sheet_secret (id, secret) values (1, 'COLLE_TON_SECRET_ICI')
  on conflict (id) do update set secret = excluded.secret;

-- p_rows = { idMembre: { "s": {"L": 1}, "p": 3000 } }
-- Les commandes sont mises à jour directement ; l'argent devient une opération « À confirmer »,
-- jamais une entrée en caisse : toute personne qui a le lien peut modifier la feuille.
create or replace function public.project_sheet_sync(p_secret text, p_id text, p_holder text, p_rows jsonb)
returns void language plpgsql security definer set search_path = public, pg_temp as $$
declare
  d jsonb; ord jsonb; k text; r jsonb; old jsonb; nom text; tt text; qq int;
  v numeric; deja numeric; reste numeric; att text; det text := coalesce(nullif(left(trim(p_holder), 60), ''), 'Responsable feuille');
begin
  if p_secret is null or length(p_secret) < 8 or p_secret like 'COLLE_TON%'
     or not exists (select 1 from sheet_secret where secret = p_secret) then
    raise exception 'secret invalide';
  end if;
  select data into d from docs where collection = 'projects' and id = p_id for update;
  if not found then raise exception 'projet introuvable'; end if;
  ord := coalesce(d->'orders', '{}'::jsonb);

  -- membres présents dans la feuille + ceux qui y étaient avant (sh = dernière ligne reçue)
  for k in select jsonb_object_keys(p_rows) union select key from jsonb_each(ord) where jsonb_typeof(value->'sh') = 'object' loop
    r := p_rows->k; old := ord->k;
    select trim(concat(data->>'nom', ' ', data->>'prenom')) into nom from docs where collection = 'members' and id = k;
    if not found then continue; end if;

    if r is null then
      if coalesce((old->>'p')::numeric, 0) > 0 or exists (select 1 from docs where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'status' = 'ok') then
        ord := jsonb_set(ord, array[k], old - 'sh');               -- déjà payé : on garde la commande
      else
        ord := ord - k;
      end if;
    elsif old->'sh' is distinct from r then
      select string_agg(key, ' + ' order by key) filter (where key <> ''), sum(value::int) into tt, qq from jsonb_each_text(r->'s');
      ord := jsonb_set(ord, array[k], coalesce(old, '{}'::jsonb)
             || jsonb_build_object('t', coalesce(tt, ''), 'q', qq, 's', r->'s', 'sh', r));
    end if;

    -- sa = montant annoncé par la feuille ; il ne bouge pas si un admin corrige ou annule l'opération
    v := coalesce((r->>'p')::numeric, 0);
    if v < 0 then raise exception 'montant invalide'; end if;
    select coalesce(sum((data->>'sa')::numeric), 0) into deja from docs
      where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'src' = 'sheet' and data->>'status' <> 'pending';
    select id into att from docs
      where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'src' = 'sheet' and data->>'status' = 'pending' limit 1 for update;
    reste := v - deja;
    if reste > 0 and att is null then
      insert into docs (collection, id, data) values ('ops', 'sh' || md5(random()::text || clock_timestamp()::text || k), jsonb_build_object(
        'type', 'in', 'date', to_char(now() at time zone 'Africa/Algiers', 'YYYY-MM-DD'), 'amount', reste, 'sa', reste,
        'project', p_id, 'member', k, 'holder', det, 'label', 'Paiement ' || nom || ' (feuille)',
        'status', 'pending', 'src', 'sheet', 'byName', 'Feuille Google'));
    elsif reste > 0 then
      update docs set data = data || jsonb_build_object('amount', reste, 'sa', reste, 'holder', det), updated_at = now()
        where collection = 'ops' and id = att and ((data->>'sa')::numeric is distinct from reste or data->>'holder' is distinct from det);
    elsif att is not null then
      delete from docs where collection = 'ops' and id = att;      -- montant effacé dans la feuille avant confirmation
    end if;
  end loop;

  if ord is distinct from d->'orders' then
    update docs set data = jsonb_set(d, '{orders}', ord), updated_at = now() where collection = 'projects' and id = p_id;
  end if;
end $$;
revoke all on function public.project_sheet_sync(text, text, text, jsonb) from public;
grant execute on function public.project_sheet_sync(text, text, text, jsonb) to anon, authenticated;

notify pgrst, 'reload schema';                                      -- rend la fonction visible tout de suite
