create table if not exists app_meta (
  id integer primary key check (id = 1),
  payload jsonb not null default '{}'::jsonb
);

create table if not exists workbook (
  id integer primary key check (id = 1),
  bytes bytea,
  filename text,
  uploaded_at timestamptz
);

insert into app_meta (id, payload)
values (1, '{}'::jsonb)
on conflict (id) do nothing;
