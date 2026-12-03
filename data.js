/* 고봉이 집무실 — 2026-12-02 기준 데이터 */
window.OFFICE = {
  owner: '혜리',
  snapshot: '2026-12-02',
  links: [
    { label: 'IP 수첩', href: 'https://gobongi9988.github.io/ip-note/' },
    { label: '영어 노트', href: 'https://gobongi9988.github.io/english-note/' },
    { label: '시동', href: 'https://gobongi9988.github.io/energy-spark/' }
  ],

  /* ── 일정 · 루틴 (4개 방 위, 오피스 최상단) ── */
  schedule: [
    {
      id: 'sch-library-lastday',
      text: '상계도서관 마지막 대출일',
      short: '도서관 마지막 대출 20시',
      date: '2026-11-30',
      when: '오늘 20:00 마감',
      note: '12/1부터 2028년 9월까지 리모델링 휴관 · 12/2 반납은 정문 무인반납함',
      tone: 'red'
    },
    {
      id: 'sch-trend2027',
      text: '《트렌드 코리아 2027》 반납',
      short: '트렌드 코리아 반납',
      date: '2026-12-02',
      when: '12월 2일(수)',
      tone: 'purple'
    },
    {
      id: 'sch-wealth',
      text: '《한국에서 부자 되는 가장 빠른 길》 반납',
      short: '부자 되는 길 반납',
      date: '2026-12-09',
      when: '12월 9일(수)',
      tone: 'purple'
    }
  ],
  routines: [
    {
      id: 'rt-morning',
      text: 'IP·라이선스 모닝 패키지 + 브랜드·테크 브리핑',
      color: '#4F7CF7',
      when: '월·수·금 08:30',
      slot: 'morning',
      days: [1, 3, 5],
      tone: 'blue'
    },
    {
      id: 'rt-blogexp',
      text: '노원구 미달 블로그 체험단 확인·신청',
      color: '#9B6BFF',
      when: '매일 09:00',
      slot: 'morning',
      days: [0, 1, 2, 3, 4, 5, 6],
      note: '여행·숙박·체험 + 배송형 상품 우선(맛집보다) · 지역 1순위 노원구, 2순위 서울 강북·강남권 · 40대 여성 맞춤, 얼굴 노출 필수·10~20대 영타깃·육아/유아는 빼고',
      tone: 'purple'
    },
    {
      id: 'rt-pay',
      text: '네이버페이 클릭적립',
      color: '#22A861',
      when: '매일 10:00',
      slot: 'day',
      days: [0, 1, 2, 3, 4, 5, 6],
      note: '잔액 13,226원',
      tone: 'green'
    }
  ],

  /* ── 자동화 알림 현황 (2026-12-01 기준 — 실제 켜고 끄기는 고봉이에게) ── */
  automations: [
    { id: 'auto-morning', icon: '☀️', text: '아침 브리핑', when: '매일 09:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '09:00' },
    { id: 'auto-blogexp', icon: '📝', text: '노원구 미달 블로그 체험단 (아침 브리핑에 포함)', when: '매일 09:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '09:00' },
    { id: 'auto-ip', icon: '📘', text: '상표권·IP·라이선스 모닝 패키지', when: '월·수·금 08:30', on: true, repeat: 'weekly', days: [1, 3, 5], time: '08:30' },
    { id: 'auto-news', icon: '📰', text: '브랜드·트렌드·테크 브리핑', when: '월·수·금 08:30', on: true, repeat: 'weekly', days: [1, 3, 5], time: '08:30' },
    { id: 'auto-pay', icon: '🍀', text: '네이버페이 클릭적립', when: '매일 10:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '10:00' },
    { id: 'auto-book', icon: '📚', text: '도서관 반납 알림', when: '12/1 · 12/8 09:00', on: true, repeat: 'once', dates: ['2026-12-01', '2026-12-08'], time: '09:00' },
    { id: 'auto-town', icon: '🏘️', text: '상계동 우리 동네 소식', when: '매일 08:00', on: false, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '08:00' },
    { id: 'auto-job', icon: '💼', text: '수·금 일일알바 알림', when: '매일 11:00', on: false, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '11:00' },
    { id: 'auto-bubble', icon: '🫧', text: '에어캡 무료나눔 알림', when: '매일 14:00', on: false, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '14:00' }
  ],

  /* ── 생리·컨디션 기록 (기본값 — 브라우저에 저장된 기록이 있으면 그게 우선) ── */
  cycle: {
    periods: [
      { id: 'cyc-seed-1', start: '2026-11-12', end: '2026-11-15' }
    ],
    cycleLength: 28,
    manualCycle: false,
    symptoms: {},
    showInSchedule: true
  },

  /* ── 6개 방 ── */
  rooms: [
    {
      id: 'study',
      emoji: '📘',
      name: '공부',
      sub: 'IP · 영어',
      tone: 'blue',
      map: { at: [20, 20], note: 'IP 234장 · 영어 노트' },
      parts: [
        {
          id: 'ipnote',
          icon: '📘',
          tone: 'blue',
          title: 'IP·라이선스 수첩',
          meta: ['6탭 · 44주제 · 234장', '월·수·금 08:30'],
          desc: '상표권·라이선스 모닝 패키지가 ip-note에 쌓여요. 상표권·라이선스·필수지식·중요·사전·기사 6탭.',
          link: { label: 'ip-note 열기', href: 'https://gobongi9988.github.io/ip-note/' },
          list: {
            id: 'study-ip',
            placeholder: '오늘 볼 주제, 사전에 찾을 용어',
            seed: [{ text: '오늘 모닝 패키지 카드 3장 훑기', done: false }]
          }
        },
        {
          id: 'english',
          icon: '✏️',
          tone: 'green',
          title: '영어 노트',
          meta: ['문자 영어 회화', '첨삭 · 완성 문장'],
          desc: '문자로 주고받은 영어 문장과 첨삭이 english-note에 쌓여요. 오늘 쓴 표현을 여기에 옮겨 적어도 좋아요.',
          link: { label: 'english-note 열기', href: 'https://gobongi9988.github.io/english-note/' },
          list: {
            id: 'study-en',
            placeholder: '외울 표현, 다시 써볼 문장',
            seed: []
          }
        }
      ]
    },
    {
      id: 'sns',
      emoji: '🎬',
      name: 'SNS',
      sub: '블로그 · 릴스 · 체험단',
      tone: 'purple',
      tiles: true,
      map: { at: [31, 57], note: '릴스 대본 · 블로그 체험단' },
      parts: [
        {
          id: 'bara',
          icon: '🎬',
          tone: 'red',
          title: '부클 바라클라바 릴스·클립 대본',
          meta: ['18초 · 얼굴 비노출 · 신고 걱정 0%', '타사 비교 없이 단독 후기'],
          desc: '어두운 상의(검정·네이비·진브라운)에 밝은 바라클라바(아이보리·연베이지·그레이)를 맞춰 찍어요. 장면은 2~3초마다 넘기고 18초 안에 끊어요. 인스타는 댓글에 “바라클라바”, 네이버 클립은 상품 태그를 꼭 달아요.',
          scenes: [
            { t: '장면 1 · 0~3초', act: '바라클라바를 툭 털어 머리부터 뒤집어쓰기 (빠른 템포)', cap: '3~4만 원대 바라클라바 부담스러워서 1만 원대 찾아옴' },
            { t: '장면 2 · 3~7초', act: '부클 원단을 손으로 쥐었다 펴는 클로즈업', cap: '싼 티 안 나는 복슬복슬 부클 원단', note: '울 12% · 두께 5mm 강조' },
            { t: '장면 3 · 7~12초', act: '라운드 코트 위에 쓰고 거울 앞 옆모습 (얼굴은 코 아래만)', cap: '코트 위에 쓰면 그냥 후드티 입은 느낌 · 후드 넉넉해서 얼굴 작아 보임' },
            { t: '장면 4 · 12~16초', act: '스트랩 끈을 양손으로 조이기 → 후드를 벗어 목도리처럼 걸치기', cap: '바람 불면 끈 조이고, 실내에선 목도리처럼 쓱' },
            { t: '장면 5 · 16~19초', act: '보유 컬러 2~3개를 나란히 두고 손으로 톡톡 짚는 컷', cap: '1만 원대면 진짜 깔별로 쟁여도 됨 · 좌표 댓글 “바라클라바”', note: '네이버 클립은 상품 태그 필수' }
          ]
        },
        {
          id: 'blog',
          icon: '📝',
          tone: 'purple',
          title: '블로그',
          meta: ['글감 → 작성 중 → 발행'],
          desc: '제목을 적고 상태 칩을 눌러 옮기면 돼요.',
          statusList: {
            id: 'sns-blog',
            placeholder: '글감이 될 제목',
            statuses: ['글감', '작성 중', '발행 완료'],
            seed: [
              { text: '겨울 시즌 소싱 정리', status: 0 },
              { text: '상표권 분쟁 사례 메모', status: 1 },
              { text: '위탁판매 시작할 때 확인한 것', status: 2 }
            ]
          }
        },
        {
          id: 'blogexp',
          icon: '🧳',
          tone: 'purple',
          title: '블로그 체험단',
          meta: ['1순위 여행·숙박·체험 + 배송형 상품', '노원구 → 서울 강북·강남권', '40대 여성 맞춤 · 얼굴 노출 제외'],
          desc: '매일 09:00 아침 브리핑에서 신청 < 모집인 미달 블로그 체험단을 3~5개 추려 드려요. 맛집보다 여행·숙박·체험을 먼저 보고, 집에서 써보는 배송형 상품 체험단도 같이 넣어요. 지역은 노원구가 1순위, 그다음 서울 강북·강남권이에요. 40대 여성인 혜리 님께 맞는 것만 추리고, 10~20대 영타깃·육아/유아 캠페인과 얼굴 노출이 필수인 건 빼요. 리픽에서 검색창에 “노원”을 치면 지역 공고가 바로 나와요. 고르신 것만 신청해요.',
          link: { label: '리픽 체험단 통합검색 (검색창에 노원)', href: 'https://www.tryrepick.com/' },
          shortcuts: [
            { label: '경쟁 낮은(미달) 공고 찾는 법', href: 'https://www.tryrepick.com/guide/low-competition' }
          ],
          list: {
            id: 'sns-blogexp',
            placeholder: '신청할 공고, 가보고 싶은 여행·숙박·체험',
            seed: [
              { text: '아침 브리핑에서 미달 공고 3~5개 받기', done: false },
              { text: '여행·숙박·체험 먼저 → 노원구, 그다음 서울 강북·강남권', done: false },
              { text: '고른 것만 신청 → 방문·포스팅 일정 체크', done: false }
            ]
          }
        }
      ]
    },
    {
      id: 'biz',
      emoji: '🛍️',
      name: '비즈니스',
      sub: '스마트스토어 · 소싱',
      tone: 'red',
      parts: [
        {
          id: 'store',
          icon: '🛍️',
          tone: 'green',
          title: '애리의발견 새 상품 · 판매채널',
          meta: ['부클 바라클라바 · 스마트스토어 신규 등록'],
          desc: '기존 상품 11277388789는 그대로 두고 새 상품으로 등록해요. 네이버는 ‘패션잡화 > 모자’ 쪽 상품만 “바라클라바” 검색에 올려 주기 때문에, 스포츠넥워머에 있으면 노출 기회가 없어요. 큰 키워드 정면 승부 대신 ‘오버핏 부클 바라클라바’ 같은 세부 조합 키워드와 릴스·블로그 유입으로 초기 판매량을 먼저 만들어요.',
          facts: [
            {
              group: '상품 등록',
              rows: [
                ['분류', '패션잡화 > 모자 > 방한모자 (스포츠넥워머에서 이동)'],
                ['상품명', '여성 부클 니트 바라클라바 울 오버핏 후드 넥워머 모자 목도리'],
                ['소재', '울 체크 필수 · 폴리 67% · 나일론 18% · 울 12% · 스판 3%'],
                ['가격', '19,900~20,900원 무료배송 · 2개 구매 시 1,000~2,000원 할인 · 포토 리뷰 적립금'],
                ['태그 10', '바라클라바 · 부클바라클라바 · 니트바라클라바 · 여성바라클라바 · 겨울바라클라바 · 후드넥워머 · 울바라클라바 · 뽀글이바라클라바 · 겨울모자 · 여자겨울코디']
              ]
            },
            {
              group: '추가 판매채널 우선순위',
              rows: [
                ['① 에이블리', '2030 여성 · 썸네일·가성비 노출에 유리 · 입점 수월'],
                ['② 지그재그', '4만 원대 수요가 검증된 시장 · 에이블리와 함께 입점 신청'],
                ['③ 쿠팡', '19,900원 무배로 가격 메리트 · 공급사 출고 속도 확인 필수']
              ]
            }
          ],
          list: {
            id: 'sns-bara',
            placeholder: '새 상품 등록·판매 다음 할 일',
            seed: [
              { text: '신규 상품 등록 — 분류·상품명·태그 교체', done: false },
              { text: '주요소재 울 체크 · 상세 상단에 울 12%·두께 5mm', done: false },
              { text: '썸네일을 코트 위 실착 컷으로 교체', done: false },
              { text: '포토 리뷰 적립금 걸고 초기 리뷰 3~5개', done: false },
              { text: '바라클라바 릴스 촬영 → 인스타·클립 업로드', done: false },
              { text: '에이블리 입점 신청 → 지그재그', done: false }
            ]
          }
        },
        {
          id: 'sourcing',
          icon: '📦',
          tone: 'amber',
          title: '오너클랜 소싱',
          meta: ['오너클랜(aerees) · 위탁판매 4년차', '생활·건강 · 패션잡화 중심'],
          desc: '주력 도매는 오너클랜(aerees). 찜한 공급사와 상품 후보를 여기에 적고, 판매가·배송비·리뷰 수를 보고 고릅니다.',
          facts: [
            {
              group: '소싱 기준',
              rows: [
                ['카테고리', '생활·건강 · 패션잡화 위주'],
                ['가격', '판매가 1만~2만 원대 · 배송비 넣고도 마진 남는 것'],
                ['공급사', '찜한 공급사 먼저 · 재고·출고 속도 확인'],
                ['검증', '타사 최저가·리뷰 수 대조하고 등록']
              ]
            }
          ],
          list: {
            id: 'biz-sourcing',
            placeholder: '찾는 상품, 찜한 공급사, 등록 후보',
            seed: [
              { text: '겨울 시즌 소싱 후보 추리기', done: false },
              { text: '찜한 공급사 재고·출고 확인', done: false }
            ]
          }
        },
        {
          id: 'storeops',
          icon: '📈',
          tone: 'blue',
          title: '스토어 운영 메모',
          meta: ['키워드 · 가격 · 리뷰'],
          desc: '상품명·태그·가격·리뷰 중 지금 손볼 것만 적어 두고 하나씩 지웁니다.',
          link: { label: '애리의발견 스토어 (공개)', href: 'https://smartstore.naver.com/aerees' },
          list: {
            id: 'biz-ops',
            placeholder: '키워드·가격·리뷰 중 지금 손볼 것',
            seed: [
              { text: '부클 바라클라바 태그 10개 정리', done: false },
              { text: '포토 리뷰 적립금 걸기', done: false }
            ]
          }
        }
      ]
    },
    {
      id: 'self',
      emoji: '📚',
      name: '자기계발',
      sub: '독서 · 기록 · 목표',
      tone: 'pink',
      parts: [
        {
          id: 'reading',
          icon: '📖',
          tone: 'green',
          title: '읽는 중 · 완독',
          meta: ['읽는 중 → 완독 → 메모'],
          desc: '칩을 눌러 상태를 옮기면 돼요.',
          statusList: {
            id: 'self-reading',
            placeholder: '읽고 싶은 책, 읽는 중인 책',
            statuses: ['읽는 중', '완독', '메모'],
            seed: []
          }
        },
        {
          id: 'growth',
          icon: '🌱',
          tone: 'amber',
          title: '자기계발 목표 · 기록',
          meta: ['올해 목표 · 이번 달 · 회고'],
          desc: '크게 잡은 목표 하나와 이번 달에 할 것, 배운 것을 적어요.',
          list: {
            id: 'self-growth',
            placeholder: '이번 달 목표, 배운 것, 다음에 할 것',
            seed: [
              { text: '올해 자기계발 목표 1개 정하기', done: false },
              { text: '이번 달에 읽을 책 2권 고르기', done: false }
            ]
          }
        },
        {
          id: 'books',
          icon: '📚',
          tone: 'purple',
          title: '독서 · 관심도서',
          meta: ['노원구립도서관 관심도서 21권', '읽고 싶은 책 · 독서 메모'],
          desc: '지금 읽는 책을 마치면 관심도서에서 골라 상호대차로 빌려요.',
          books: [
            '사물의 소멸', '리추얼의 종말', '시간의 향기', '공명',
            '아무것도 하지 않는 법', '소유냐 존재냐', '시지프 신화', '월든',
            '마음의 어휘력', '악인론', '고요하고 단단하게, 채근담',
            '감정은 패턴이다', '부의 인문학', '생각에 관한 생각',
            '매일의 기록이 특별해지는 아이패드 캘리그라피'
          ],
          booksTotal: 21,
          link: { label: '노원구립도서관', href: 'https://www.nowonlib.kr/' },
          list: {
            id: 'faith-books',
            placeholder: '독서 메모, 인용하고 싶은 문장',
            seed: []
          }
        }
      ]
    },
    {
      id: 'health',
      emoji: '🌿',
      name: '건강·미용',
      sub: '주기 · 몸풀기 · 관리',
      tone: 'green',
      map: { at: [80, 62], note: '생리·컨디션 케어' },
      parts: [
        {
          id: 'cycle',
          icon: '🩸',
          tone: 'pink',
          title: '생리·컨디션 케어',
          meta: ['주기 기록 · 배란·가임기', '오늘 증상 체크'],
          desc: '시작일을 넣어두면 다음 예정일·배란일·가임기와 주기별 컨디션 분석이 바로 나와요.',
          cycle: true
        },
        {
          id: 'spark',
          icon: '🤸',
          tone: 'amber',
          title: '몸풀기 · 페이스요가',
          meta: ['몸풀기 35개', '페이스요가 5종 · 두피마사지'],
          desc: '시동 앱에서 기분 따라 골라 하면 돼요.',
          link: { label: '시동 열기', href: 'https://gobongi9988.github.io/energy-spark/' },
          list: {
            id: 'health-spark',
            placeholder: '오늘 해볼 동작, 몸 상태 메모',
            seed: []
          }
        },
        {
          id: 'care',
          icon: '💊',
          tone: 'pink',
          title: '관리 메모',
          meta: ['영양제 · 루틴'],
          desc: '먹는 것, 바르는 것, 주기적으로 챙길 것.',
          list: {
            id: 'health-care',
            placeholder: '영양제, 피부·두피 관리',
            seed: []
          }
        }
      ]
    },
    {
      id: 'faith',
      emoji: '🙏',
      name: '신앙·마인드',
      sub: '감사 · 기도',
      tone: 'amber',
      map: { at: [73, 23], note: '관심도서 21권' },
      parts: [
        {
          id: 'prayer',
          icon: '🙏',
          tone: 'amber',
          title: '감사 · 기도 메모',
          meta: ['직접 적고 체크'],
          desc: '오늘 감사한 것, 기도 제목, 마음에 남은 한 줄.',
          list: {
            id: 'faith-prayer',
            placeholder: '감사 · 기도 · 마음에 남은 것',
            seed: []
          }
        },
      ]
    },
    {
      id: 'routine',
      emoji: '⏰',
      name: '루틴',
      sub: '추가 · 순서 · 달력 · 알림',
      tone: 'blue',
      map: { at: [50, 88], note: '일일 루틴 체크' },
      parts: [
        {
          id: 'today',
          icon: '⏰',
          tone: 'amber',
          title: '루틴 관리',
          routineToday: true
        },
        {
          id: 'month',
          icon: '🗓️',
          tone: 'green',
          title: '이번 달 루틴 달력',
          routineMonth: true
        },
        {
          id: 'auto',
          icon: '🔔',
          tone: 'amber',
          title: '자동화 알림',
          automation: true
        }
      ]
    }
  ]
};
