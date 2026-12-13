-- Multiple concurrent document reviews (replaces single-row workbook + review meta).

create table if not exists reviews (
  id text primary key,
  filename text,
  kind text not null default 'workbook',
  title text,
  uploaded_at timestamptz,
  uploader_sub text,
  meta jsonb not null default '{}'::jsonb,
  bytes bytea
);

create index if not exists reviews_uploaded_at_idx on reviews (uploaded_at desc nulls last);
