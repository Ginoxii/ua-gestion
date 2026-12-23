-- Feuilles Google des projets + cotisations reliées à l'argent.
-- À coller dans Supabase > SQL Editor DU PROJET DU SITE, après avoir remplacé COLLE_TON_SECRET_ICI (ligne « values »)
-- par la valeur de SHEET_SECRET (script Google > Paramètres du projet > Propriétés du script).
-- Déjà installé une première fois ? Laisse COLLE_TON_SECRET_ICI : ton secret enregistré est gardé.
-- Ne mets JAMAIS le vrai secret dans ce fichier sur GitHub : le dépôt est public. Relançable sans risque.

create table if not exists public.sheet_secret (id int primary key default 1 check (id = 1), secret text not null);
alter table public.sheet_secret enable row level security;          -- aucune règle = illisible depuis le site
revoke all on public.sheet_secret from anon, authenticated;
insert into public.sheet_secret (id, secret) values (1, 'COLLE_TON_SECRET_ICI')
  on conflict (id) do update set secret = excluded.secret where excluded.secret not like 'COLLE_TON%';

-- Journal des feuilles : chaque changement fait par un collecteur, avant / après. Lisible par les admins seulement.
create table if not exists public.sheet_log (
  id bigint generated always as identity primary key, at timestamptz not null default now(),
  project text not null, member text not null, holder text, old jsonb, new jsonb);
create index if not exists sheet_log_project on public.sheet_log (project, at desc);
alter table public.sheet_log enable row level security;
revoke all on public.sheet_log from anon, authenticated;
grant select on public.sheet_log to authenticated;
drop policy if exists sheet_log_admin on public.sheet_log;
create policy sheet_log_admin on public.sheet_log for select to authenticated
  using (exists (select 1 from public.profiles p where p.user_id = auth.uid() and p.role = 'admin'));

-- p_rows = { idMembre: { "s": {"L": 1}, "p": 3000, "h": "Karim" } } ; p_sheet = identifiant de la feuille
-- Les commandes sont mises à jour directement ; l'argent devient une opération « À confirmer »,
-- jamais une entrée en caisse : toute personne qui a le lien peut modifier la feuille.
drop function if exists public.project_sheet_sync(text, text, text, jsonb);
create or replace function public.project_sheet_sync(p_secret text, p_id text, p_holder text, p_rows jsonb, p_sheet text default '')
returns void language plpgsql security definer set search_path = public, pg_temp as $$
declare
  d jsonb; ord jsonb; k text; r jsonb; old jsonb; nom text; tt text; qq int;
  v numeric; deja numeric; reste numeric; att text; det text;
begin
  if p_secret is null or length(p_secret) < 8 or p_secret like 'COLLE_TON%'
     or not exists (select 1 from sheet_secret where secret = p_secret) then
    raise exception 'secret invalide';
  end if;
  select data into d from docs where collection = 'projects' and id = p_id for update;
  if not found then raise exception 'projet introuvable'; end if;
  ord := coalesce(d->'orders', '{}'::jsonb);

  -- membres présents dans la feuille + ceux que CETTE feuille avait envoyés avant (sh = dernière ligne reçue)
  for k in select jsonb_object_keys(p_rows) union select key from jsonb_each(ord)
           where jsonb_typeof(value->'sh') = 'object' and coalesce(value->>'shf', '') = p_sheet loop
    r := p_rows->k; old := ord->k;
    det := coalesce(nullif(left(trim(coalesce(r->>'h', p_holder)), 60), ''), 'Responsable feuille');
    r := r - 'h';
    select trim(concat(data->>'nom', ' ', data->>'prenom')) into nom from docs where collection = 'members' and id = k;
    if not found then continue; end if;

    if r is null then
      insert into sheet_log (project, member, old, new) values (p_id, k, old->'sh', null);
      if coalesce((old->>'p')::numeric, 0) > 0 or exists (select 1 from docs where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'status' = 'ok') then
        ord := jsonb_set(ord, array[k], old - 'sh' - 'shf');       -- déjà payé : on garde la commande
      else
        ord := ord - k;
      end if;
    elsif old->'sh' is distinct from r or coalesce(old->>'shf', '') <> p_sheet then
      if coalesce(old->>'shf', '') = p_sheet or coalesce((r->>'p')::numeric, 0) > 0 then
        insert into sheet_log (project, member, holder, old, new) values (p_id, k, det, case when coalesce(old->>'shf', '') = p_sheet then old->'sh' end, r);
      end if;
      select string_agg(key, ' + ' order by key) filter (where key <> ''), sum(value::int) into tt, qq from jsonb_each_text(r->'s');
      ord := jsonb_set(ord, array[k], coalesce(old, '{}'::jsonb)
             || jsonb_build_object('t', coalesce(tt, ''), 'q', qq, 's', r->'s', 'sh', r, 'shf', p_sheet));
    end if;

    -- sa = montant annoncé par la feuille ; il ne bouge pas si un admin corrige ou annule l'opération
    v := coalesce((r->>'p')::numeric, 0);
    if v < 0 then raise exception 'montant invalide'; end if;
    select coalesce(sum((data->>'sa')::numeric), 0) into deja from docs
      where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'src' = 'sheet'
        and coalesce(data->>'fs', '') = p_sheet and data->>'status' <> 'pending';
    select id into att from docs
      where collection = 'ops' and data->>'project' = p_id and data->>'member' = k and data->>'src' = 'sheet'
        and coalesce(data->>'fs', '') = p_sheet and data->>'status' = 'pending' limit 1 for update;
    reste := v - deja;
    if reste > 0 and att is null then
      insert into docs (collection, id, data) values ('ops', 'sh' || md5(random()::text || clock_timestamp()::text || k), jsonb_build_object(
        'type', 'in', 'date', to_char(now() at time zone 'Africa/Algiers', 'YYYY-MM-DD'), 'amount', reste, 'sa', reste,
        'project', p_id, 'member', k, 'holder', det, 'label', 'Paiement ' || nom || ' (feuille)',
        'status', 'pending', 'src', 'sheet', 'fs', p_sheet, 'byName', 'Feuille Google'));
    elsif reste > 0 then
      update docs set data = data || jsonb_build_object('amount', reste, 'sa', reste, 'holder', det), updated_at = now()
        where collection = 'ops' and id = att and ((data->>'sa')::numeric is distinct from reste or data->>'holder' is distinct from det);
    elsif att is not null then                                     -- montant effacé avant confirmation : on garde la trace
      update docs set data = data || jsonb_build_object('status', 'void', 'sa', 0, 'label', 'Paiement ' || nom || ' (effacé dans la feuille)'), updated_at = now()
        where collection = 'ops' and id = att;
    end if;
  end loop;

  if ord is distinct from d->'orders' then
    update docs set data = jsonb_set(d, '{orders}', ord), updated_at = now() where collection = 'projects' and id = p_id;
  end if;
end $$;
revoke all on function public.project_sheet_sync(text, text, text, jsonb, text) from public;
grant execute on function public.project_sheet_sync(text, text, text, jsonb, text) to anon, authenticated;

-- Remises déclarées par les collecteurs. p_rows = { "onglet-ligne": { "a": 5000, "h": "Karim" } }
-- Chaque ligne = une opération « remise » À confirmer. Une remise déjà confirmée n'est jamais modifiée :
-- sa = dernier montant déclaré, le site signale la différence. Renvoie l'état de chaque ligne pour l'afficher dans la feuille.
create or replace function public.sheet_remit(p_secret text, p_id text, p_sheet text, p_rows jsonb)
returns jsonb language plpgsql security definer set search_path = public, pg_temp as $$
declare k text; r jsonb; o jsonb; oid text; a numeric; det text; res jsonb := '{}'::jsonb;
begin
  if p_secret is null or length(p_secret) < 8 or p_secret like 'COLLE_TON%'
     or not exists (select 1 from sheet_secret where secret = p_secret) then
    raise exception 'secret invalide';
  end if;
  if coalesce(p_sheet, '') = '' then raise exception 'feuille manquante'; end if;
  perform 1 from docs where collection = 'projects' and id = p_id for update;   -- une seule mise à jour à la fois
  if not found then raise exception 'projet introuvable'; end if;
  for k in select jsonb_object_keys(p_rows) union select data->>'ln' from docs
           where collection = 'ops' and data->>'src' = 'remise' and data->>'fs' = p_sheet loop
    r := p_rows->k; a := coalesce((r->>'a')::numeric, 0);
    if a < 0 or a > 10000000 then raise exception 'montant invalide'; end if;
    det := coalesce(nullif(left(trim(r->>'h'), 60), ''), 'Responsable feuille');
    oid := 'rm' || md5(p_sheet || '/' || k);
    select data into o from docs where collection = 'ops' and id = oid for update;
    if not found then
      if a = 0 then continue; end if;
      o := jsonb_build_object('type', 'tr', 'rec', true, 'date', to_char(now() at time zone 'Africa/Algiers', 'YYYY-MM-DD'),
        'amount', a, 'att', a, 'sa', a, 'from', det, 'to', 'Caisse (Abdou)', 'project', '', 'label', 'Remise déclarée dans la feuille',
        'status', 'pending', 'src', 'remise', 'fs', p_sheet, 'ln', k, 'byName', 'Feuille Google');
      insert into docs (collection, id, data) values ('ops', oid, o);
      insert into sheet_log (project, member, holder, old, new) values (p_id, 'remise', det, null, jsonb_build_object('p', a));
    elsif (o->>'sa')::numeric is distinct from a or (o->>'status' = 'pending' and o->>'from' is distinct from det) then
      if (o->>'sa')::numeric is distinct from a then
        insert into sheet_log (project, member, holder, old, new) values (p_id, 'remise', case when a > 0 then det else o->>'from' end, jsonb_build_object('p', o->'sa'), jsonb_build_object('p', a));
      end if;
      if o->>'status' = 'ok' then o := o || jsonb_build_object('sa', a);
      elsif a = 0 then o := o || jsonb_build_object('sa', 0, 'status', 'void');
      else o := o || jsonb_build_object('sa', a, 'amount', a, 'att', a, 'from', det, 'status', 'pending'); end if;
      update docs set data = o, updated_at = now() where collection = 'ops' and id = oid;
    end if;
    if a > 0 or o->>'status' = 'ok' then
      res := res || jsonb_build_object(k, jsonb_build_object('st', o->>'status', 'a', (o->>'amount')::numeric));
    end if;
  end loop;
  return res;
end $$;
revoke all on function public.sheet_remit(text, text, text, jsonb) from public;
grant execute on function public.sheet_remit(text, text, text, jsonb) to anon, authenticated;

-- Dépenses notées par le trésorier. p_rows = { "idLigne": { a: montant, d: date, c: type, p: idProjet, b: payé à, l: détail } }
-- Chaque ligne cochée = une sortie « À confirmer ». Une dépense confirmée n'est plus modifiée : le site signale la différence.
-- Renvoie l'état des lignes (st) et la liste des projets (pj) pour la liste déroulante de la feuille.
create or replace function public.sheet_out(p_secret text, p_sheet text, p_rows jsonb)
returns jsonb language plpgsql security definer set search_path = public, pg_temp as $$
declare k text; r jsonb; n jsonb; o jsonb; oid text; a numeric; pj text; st jsonb := '{}'::jsonb; lst jsonb;
begin
  if p_secret is null or length(p_secret) < 8 or p_secret like 'COLLE_TON%'
     or not exists (select 1 from sheet_secret where secret = p_secret) then
    raise exception 'secret invalide';
  end if;
  if coalesce(p_sheet, '') = '' then raise exception 'feuille manquante'; end if;
  perform pg_advisory_xact_lock(hashtext('sheet_out' || p_sheet));              -- une seule mise à jour à la fois
  for k in select jsonb_object_keys(p_rows) union select data->>'ln' from docs
           where collection = 'ops' and data->>'src' = 'depense' and data->>'fs' = p_sheet loop
    r := p_rows->k; a := coalesce((r->>'a')::numeric, 0);
    if a < 0 or a > 100000000 then raise exception 'montant invalide'; end if;
    select id into pj from docs where collection = 'projects' and id = r->>'p';
    n := jsonb_build_object('a', a, 'd', coalesce(r->>'d', ''), 'c', left(coalesce(nullif(trim(r->>'c'), ''), 'Autre'), 40),
      'p', coalesce(pj, ''), 'b', left(trim(coalesce(r->>'b', '')), 60), 'l', left(trim(coalesce(r->>'l', '')), 200));
    oid := 'dp' || md5(p_sheet || '/' || k);
    select data into o from docs where collection = 'ops' and id = oid for update;
    if not found then
      if a = 0 then continue; end if;
      o := jsonb_build_object('type', 'out', 'from', 'Caisse (Abdou)', 'status', 'pending', 'src', 'depense', 'fs', p_sheet, 'ln', k,
        'date', to_char(now() at time zone 'Africa/Algiers', 'YYYY-MM-DD'), 'byName', 'Feuille Google (dépenses)');
    elsif o->'sr' = n or (a = 0 and (o->>'sa')::numeric = 0) then
      if a > 0 or o->>'status' = 'ok' then st := st || jsonb_build_object(k, jsonb_build_object('st', o->>'status', 'a', (o->>'amount')::numeric)); end if;
      continue;
    end if;
    insert into sheet_log (project, member, holder, old, new) values (coalesce(nullif(n->>'p', ''), o->>'project', ''), 'depense', 'Trésorier',
      case when o ? 'sr' then (o->'sr') || jsonb_build_object('p', o->'sa') end, n || jsonb_build_object('p', a));
    if o->>'status' = 'ok' then o := o || jsonb_build_object('sa', a, 'sr', n);
    elsif a = 0 then o := o || jsonb_build_object('sa', 0, 'sr', n, 'status', 'void');
    else
      o := o || jsonb_build_object('status', 'pending', 'amount', a, 'att', a, 'sa', a, 'sr', n, 'cat', n->'c', 'project', n->'p', 'ben', n->'b', 'label', n->'l');
      if n->>'d' ~ '^\d{4}-\d\d-\d\d$' then o := o || jsonb_build_object('date', n->'d'); end if;
    end if;
    insert into docs (collection, id, data) values ('ops', oid, o)
      on conflict (collection, id) do update set data = excluded.data, updated_at = now();
    if a > 0 or o->>'status' = 'ok' then st := st || jsonb_build_object(k, jsonb_build_object('st', o->>'status', 'a', (o->>'amount')::numeric)); end if;
  end loop;
  select coalesce(jsonb_object_agg(id, data->>'name'), '{}'::jsonb) into lst from docs
    where collection = 'projects' and (coalesce(data->>'deleted', '') <> 'true'            -- supprimé mais déjà utilisé ici : on le garde
      or id in (select data->>'project' from docs where collection = 'ops' and data->>'src' = 'depense' and data->>'fs' = p_sheet));
  return jsonb_build_object('st', st, 'pj', lst);
end $$;
revoke all on function public.sheet_out(text, text, jsonb) from public;
grant execute on function public.sheet_out(text, text, jsonb) to anon, authenticated;

-- Paiement d'une cotisation : le payé du membre ET l'opération d'argent, ensemble ou pas du tout.
-- Admin = confirmé tout de suite ; contributeur = « À confirmer ». Une baisse crée une opération négative (rien n'est effacé).
create or replace function public.cot_pay(p_cot text, p_member text, p_amount numeric, p_holder text)
returns void language plpgsql security definer set search_path = public, pg_temp as $$
declare rl text; d jsonb; nom text; diff numeric;
begin
  select role into rl from profiles where user_id = auth.uid();
  if rl is null or rl not in ('admin', 'contrib') then raise exception 'accès refusé'; end if;
  if p_amount is null or p_amount < 0 or p_amount > 10000000 then raise exception 'montant invalide'; end if;
  select data into d from docs where collection = 'cotisations' and id = p_cot for update;
  if not found then raise exception 'cotisation introuvable'; end if;
  select trim(concat(data->>'nom', ' ', data->>'prenom')) into nom from docs where collection = 'members' and id = p_member;
  if not found then raise exception 'membre introuvable'; end if;
  diff := p_amount - coalesce((d->'paid'->>p_member)::numeric, 0);
  if diff = 0 then return; end if;
  update docs set data = jsonb_set(d, '{paid}', coalesce(d->'paid', '{}'::jsonb) || jsonb_build_object(p_member, p_amount)), updated_at = now()
    where collection = 'cotisations' and id = p_cot;
  insert into docs (collection, id, data) values ('ops', 'ct' || md5(random()::text || clock_timestamp()::text || p_member), jsonb_build_object(
    'type', 'in', 'date', to_char(now() at time zone 'Africa/Algiers', 'YYYY-MM-DD'), 'amount', diff, 'project', '', 'cot', p_cot, 'member', p_member,
    'holder', coalesce(nullif(left(trim(p_holder), 60), ''), 'Caisse (Abdou)'),
    'label', case when diff < 0 then 'Correction cotisation ' else 'Cotisation ' end || coalesce(d->>'title', '') || ' — ' || nom,
    'status', case when rl = 'admin' then 'ok' else 'pending' end, 'by', auth.uid(), 'byName', coalesce(auth.jwt()->>'email', '')));
end $$;
revoke all on function public.cot_pay(text, text, numeric, text) from public, anon;
grant execute on function public.cot_pay(text, text, numeric, text) to authenticated;

notify pgrst, 'reload schema';                                      -- rend les fonctions visibles tout de suite
