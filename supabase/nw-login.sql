-- 네이버웍스 로그인용 컬럼 추가 (Supabase > SQL Editor 에 붙여넣고 Run)
-- 직원별 네이버웍스 계정 이메일. 소문자로 저장, 두 직원이 같은 계정을 쓰지 못하게 막음.
alter table "직원" add column if not exists "nwEmail" text;
create unique index if not exists "직원_nwEmail_uniq"
  on "직원" (lower("nwEmail"))
  where "nwEmail" is not null and "nwEmail" <> '';
