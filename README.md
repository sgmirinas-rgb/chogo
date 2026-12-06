# 초고 (1단계)

## 설정 순서
1. Supabase > SQL Editor 에 `supabase.sql` 내용을 붙여넣고 Run
2. (개인용이면) Supabase > Authentication > Providers > Email 에서 "Confirm email" 끄기 → 가입 즉시 로그인
3. 이 폴더를 새 GitHub 저장소에 올리기 (`.env`는 올리지 않기)
4. Vercel에서 저장소 연결 → Environment Variables 에 아래 두 개 입력 후 Deploy
   - `VITE_SUPABASE_URL`
   - `VITE_SUPABASE_ANON_KEY` (anon 또는 publishable 키)
5. 배포된 주소에서 가입 → 컴퓨터·아이패드·폰에서 같은 계정으로 로그인

## 로컬 실행
`cp .env.example .env` 후 값 채우고 `npm install && npm run dev`

## 1단계 기능
로그인 / 폴더·글 트리 / 서식 에디터 / 자동 저장 / 동시 수정 충돌 경고 / 검색 / 백업(.json)·원고(.txt) 내려받기
