/* 고봉이 집무실 — 2026-12-01 기준 데이터 */
window.OFFICE = {
  owner: '혜리',
  snapshot: '2026-12-01',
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
      emoji: '📘',
      color: '#4F7CF7',
      mins: 15,
      when: '월·수·금 08:30',
      slot: 'morning',
      days: [1, 3, 5],
      tone: 'blue'
    },
    {
      id: 'rt-blogexp',
      text: '노원구 미달 블로그 체험단 확인·신청',
      emoji: '📝',
      color: '#9B6BFF',
      mins: 10,
      when: '매일 09:00',
      slot: 'morning',
      days: [0, 1, 2, 3, 4, 5, 6],
      note: '여행·숙박·체험 + 배송형 상품 우선(맛집보다) · 지역 1순위 노원구, 2순위 서울 강북·강남권 · 40대 여성 맞춤, 얼굴 노출 필수·10~20대 영타깃·육아/유아는 빼고',
      tone: 'purple'
    },
    {
      id: 'rt-pay',
      text: '네이버페이 클릭적립',
      emoji: '🍀',
      color: '#22A861',
      mins: 3,
      when: '매일 10:00',
      slot: 'day',
      days: [0, 1, 2, 3, 4, 5, 6],
      note: '잔액 13,226원',
      tone: 'green'
    },
    {
      id: 'rt-saesonyeon',
      text: '새소년 새 소식 확인',
      emoji: '🎸',
      color: '#F6C641',
      mins: 3,
      when: '매주 월 12:00',
      slot: 'day',
      days: [1],
      tone: 'purple'
    }
  ],

  /* ── 자동화 알림 현황 (2026-12-01 기준 — 실제 켜고 끄기는 고봉이에게) ── */
  automations: [
    { id: 'auto-morning', icon: '☀️', text: '아침 브리핑', when: '매일 09:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '09:00' },
    { id: 'auto-blogexp', icon: '📝', text: '노원구 미달 블로그 체험단 (아침 브리핑에 포함)', when: '매일 09:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '09:00' },
    { id: 'auto-ip', icon: '📘', text: '상표권·IP·라이선스 모닝 패키지', when: '월·수·금 08:30', on: true, repeat: 'weekly', days: [1, 3, 5], time: '08:30' },
    { id: 'auto-news', icon: '📰', text: '브랜드·트렌드·테크 브리핑', when: '월·수·금 08:30', on: true, repeat: 'weekly', days: [1, 3, 5], time: '08:30' },
    { id: 'auto-pay', icon: '🍀', text: '네이버페이 클릭적립', when: '매일 10:00', on: true, repeat: 'daily', days: [0, 1, 2, 3, 4, 5, 6], time: '10:00' },
    { id: 'auto-band', icon: '🎸', text: '새소년 공연·티켓·굿즈 소식', when: '매주 월 12:00', on: true, repeat: 'weekly', days: [1], time: '12:00' },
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

  /* ── 5개 방 ── */
  rooms: [
    {
      id: 'study',
      emoji: '📘',
      name: '공부',
      sub: 'IP · 영어',
      tone: 'blue',
      map: { at: [20, 20], note: 'IP 234장 · 영어 노트' },
      bubble: [
        'IP 수첩 44주제·234장까지 쌓였어요.',
        '영어 표현도 여기 같이 모아둘게요.'
      ],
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
      sub: '블로그 · 쇼츠',
      tone: 'purple',
      map: { at: [31, 57], note: '쇼츠 2편 · 블로그 체험단' },
      bubble: [
        '쇼츠 2편 오피스텔 썰 대본 완료 — 다음은 녹음·편집이에요.',
        '블로그는 상태 칩 눌러서 바로 옮기면 돼요.',
        '체험단은 여행·숙박·체험과 배송형 상품부터, 노원구 → 강북·강남권 순으로 봐요.',
      ],
      parts: [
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
        },
        {
          id: 'shorts',
          icon: '🎞️',
          tone: 'red',
          title: '유튜브 쇼츠',
          meta: ['해외 이슈 · 랭킹 썰', '발그림 5컷'],
          desc: '1편은 끝났고 2편 대본까지 나왔어요. 다음은 2편 녹음·편집.',
          list: {
            id: 'sns-shorts',
            placeholder: '다음 편 소재, 대본 아이디어',
            seed: [
              { text: '방향 — 해외 이슈·재밌는 랭킹 썰', done: true },
              { text: '1편 5컷 완성 — 플로리다 다이아 절도', done: true },
              { text: '캐릭터 확정 — 살구색 발그림', done: true },
              { text: '2편 대본 완료 — 오피스텔 썰', done: true },
              { text: '2편 녹음·편집 (캡컷)', done: false }
            ]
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
      bubble: [
        '생리 예정일·컨디션은 여기서 확인!',
        '시동 앱 몸풀기·페이스요가도 바로 열 수 있어요.'
      ],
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
      sub: '감사 · 기도 · 독서',
      tone: 'amber',
      map: { at: [73, 23], note: '관심도서 21권' },
      bubble: [
        '관심도서 21권 모아뒀어요.',
        '오늘의 감사·기도 메모도 편하게 적어두세요.'
      ],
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
        {
          id: 'books',
          icon: '📚',
          tone: 'purple',
          title: '철학 · 마인드 독서',
          meta: ['노원구립도서관 관심도서 21권', '읽는 중'],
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
      id: 'routine',
      emoji: '⏰',
      name: '루틴',
      sub: '오늘 · 이번 달 · 자동화 알림',
      tone: 'blue',
      map: { at: [50, 88], note: '오늘 루틴 체크' },
      bubble: [
        '오늘 루틴은 여기서 바로 체크하면 돼요.',
        '일정 탭의 반복 루틴과 같은 목록이에요.'
      ],
      parts: [
        {
          id: 'today',
          icon: '⏰',
          tone: 'amber',
          title: '오늘 루틴',
          meta: ['아침 · 낮 · 저녁', '색 동그라미 · 개수 제한 없음'],
          desc: '오늘 도는 루틴만 순서대로. 루틴마다 색 동그라미로 구분되고, 몇 개든 이어서 추가할 수 있어요.',
          routineToday: true
        },
        {
          id: 'month',
          icon: '🗓️',
          tone: 'green',
          title: '이번 달 루틴 달력',
          meta: ['월별 요약', '완료한 루틴 색 동그라미'],
          desc: '루틴을 마친 날에 그 루틴 색깔 동그라미가 붙어요. 어떤 루틴을 했는지 색으로 바로 보여요.',
          routineMonth: true
        },
        {
          id: 'auto',
          icon: '🔔',
          tone: 'amber',
          title: '자동화 알림 현황',
          meta: ['알림 10개', '토글 · 요일·시간 편집'],
          desc: '토글로 바로 켜고 끄고, 편집에서 요일·시간을 바꿔요. 바꾼 설정은 복사해서 고봉이에게 보내면 반영돼요.',
          automation: true
        }
      ]
    }
  ]
};
