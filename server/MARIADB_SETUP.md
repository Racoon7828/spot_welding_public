# MariaDB 전환 - 설치·이관 절차

2026-09-01. SQLite 파일 하나(`usage.db`)에서 MariaDB로 옮겼다.
**아래는 전부 도경님 PC(서버가 도는 그 컴퓨터)에서 실행한다.**

---

## 0. 왜 바꿨나

| | SQLite | MariaDB |
|---|---|---|
| 동시 쓰기 | 파일 잠금 - 팀원이 동시에 쓰면 대기·실패 | 서버가 처리 |
| 백업 | 파일 복사 | 덤프·복제 등 DB 기능 그대로 |
| 원격 조회 | 불가 (파일을 넘겨야 함) | 계정 주면 바로 |
| 설치 | 필요 없음 | MariaDB가 떠 있어야 함 |

마지막 줄이 유일한 손해다. **MariaDB가 꺼져 있으면 서버가 안 뜬다.**
다만 데스크톱 앱은 서버가 없어도 정확일치·유사조건으로 조건표를 만든다
(ML 예측만 빠진다) - 조건표 생성 자체가 막히지는 않는다.

---

## 1. 준비 (한 번만)

### 1-1. 드라이버 설치

```
cd spot_welding_v3\server
pip install -r requirements.txt
```

PyMySQL은 순수 파이썬이라 Windows에서 컴파일러 없이 그냥 깔린다.

### 1-2. DB와 계정 만들기

MariaDB 콘솔(HeidiSQL이나 `mysql -u root -p`)에서:

```sql
CREATE DATABASE spot_welding
  DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;

CREATE USER 'spot'@'localhost' IDENTIFIED BY '원하는_비밀번호';
GRANT ALL PRIVILEGES ON spot_welding.* TO 'spot'@'localhost';
FLUSH PRIVILEGES;
```

- `utf8mb4`가 중요하다. 재질명·차종명에 한글이 들어간다.
- 접속은 **localhost만** 열면 된다. 팀원 PC는 MariaDB에 직접 안 붙고
  Flask 서버(5000번)에만 붙기 때문이다.

### 1-3. 접속 정보 파일

```
copy db_config.example.json db_config.json
```

`db_config.json`을 열어 `password`를 채운다.
**이 파일은 `.gitignore`에 있어서 git에 안 올라간다.** 절대 커밋하지 말 것.

```json
{
  "host": "127.0.0.1",
  "port": 3306,
  "user": "spot",
  "password": "여기에_비밀번호",
  "database": "spot_welding",
  "charset": "utf8mb4"
}
```

---

## 2. 접속 확인

```
python preflight.py
```

`MariaDB 접속 ... 접속 성공 - MariaDB 10.x` 가 나와야 다음으로 간다.
안 되면 여기서 멈추고 원인부터 잡는다(대부분 비밀번호나 서비스 미기동).

---

## 3. 기존 5,776건 옮기기

```
python migrate_sqlite_to_mariadb.py            # 먼저 확인만 (아무것도 안 바꿈)
python migrate_sqlite_to_mariadb.py --commit   # 실제 이관
```

마지막에 검산이 찍힌다:

```
검산
  records        원본 5776 -> 대상 5776  OK
  spec_entries   원본 N    -> 대상 N     OK
  전류 합계       원본 ... -> 대상 ...   OK
전부 일치합니다. 이관 완료.
```

**`usage.db`는 지우지 말 것.** 읽기 전용으로만 열었으므로 그대로 남아 있고,
이관이 잘못되면 다시 돌릴 수 있는 유일한 원본이다.

---

## 4. 서버 기동·재학습

```
python app.py
```

그리고 브라우저나 curl로 재학습을 한 번 돌린다:

```
curl -X POST http://localhost:5000/retrain
```

`{"trained": true, "n_rows": 5776, ...}` 가 나오면 끝이다.

---

## 5. 달라진 점 (코드 쓰는 사람용)

- `db.DB_PATH` 는 없어졌다. 지금 어느 DB를 보는지는 `db.describe_target()`.
- `db.get_conn()` 은 여전히 `conn.execute(sql, params)` / `commit()` / `close()` 를 받고,
  플레이스홀더도 예전처럼 `?` 를 쓴다 (`db._Conn` 이 `%s` 로 바꿔준다).
  그래서 기존 스크립트가 거의 그대로 돈다.
- 행은 **dict** 로 나온다. `r["source"]` 는 되지만 `r[0]` 같은 위치 접근은 안 된다.
- `FORCE` 가 MySQL 예약어라 SQL 안에서 컬럼명은 백틱으로 감싼다: `` `force` ``.
- 파일 복사 백업 대신 `db.dump_backup()` (JSON 덤프). `reseed_all.py` / `reset_db.py`
  가 되돌릴 수 없는 작업 전에 자동으로 부른다.
- 대량 삽입은 `db.insert_record(..., conn=conn)` 으로 연결을 재사용한다.
  DB 서버는 접속 자체가 비싸서, 시딩처럼 수천 건 넣을 때 매 건 새로 열면 느리다.

### 손 안 댄 것

`app.py` / `ml.py` / `lookup.py` / `server_client.py` 는 한 줄도 안 바뀌었다.
`db.py`의 공개 함수 이름·인자·반환값을 그대로 유지했기 때문이다.

### 참고용으로만 남긴 스크립트

`audit_live_log_pulses0.py` · `fix_lx3_and_pedr_outliers.py` ·
`insert_rear_pedr_fix.py` · `seed_nq5a.py` 는 SQLite 시절 1회성 도구다
(2026-08 실행 완료). 실행하면 안내 메시지를 내고 멈춘다 - 무슨 문제를
어떻게 고쳤는지가 각 파일 독스트링에 남아 있어서 지우지 않았다.
