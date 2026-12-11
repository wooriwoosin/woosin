-- 네이버웍스 로그인 전용으로 전환 (Supabase > SQL Editor 에 붙여넣고 Run)
-- 인트라넷 화면의 아이디/비번 칸은 없어졌지만, 예전 비밀번호(빈칸 직원은 공용 기본비번)는
-- Supabase 에 그대로 남아 있어 마음만 먹으면 직접 로그인할 수 있다. 아래로 완전히 막는다.

-- 1) 모든 직원 로그인 계정의 비밀번호를 아무도 모르는 무작위 값으로 바꿈
--    (네이버웍스 로그인은 비밀번호를 쓰지 않으므로 영향 없음)
update auth.users
   set encrypted_password = extensions.crypt(gen_random_uuid()::text || gen_random_uuid()::text, extensions.gen_salt('bf'))
 where email like '%@woosin.local';

-- 2) 직원 테이블에 평문으로 남아 있던 예전 로그인 비밀번호 삭제
--    (코스/IDMS/PC 등 업무 계정 비밀번호 칸은 건드리지 않음 — 'pw' 칸만)
update "직원" set pw = null where pw is not null;
