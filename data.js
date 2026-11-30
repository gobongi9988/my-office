/* 고봉이 집무실 — 2026-11-30 기준 데이터 */
window.OFFICE = {
  owner: '혜리',
  snapshot: '2026-11-30',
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
      when: '월·수·금 08:30',
      tone: 'blue'
    },
    {
      id: 'rt-pay',
      text: '네이버페이 클릭적립',
      when: '매일 10:00',
      note: '잔액 13,226원',
      tone: 'green'
    },
    {
      id: 'rt-saesonyeon',
      text: '새소년 새 소식 확인',
      when: '매주 월 12:00',
      tone: 'purple'
    }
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
      sub: 'IP · 영어 · 중국어',
      tone: 'blue',
      map: { at: [20, 20], note: 'IP 234장 · 영어·중국어' },
      bubble: [
        'IP 수첩 44주제·234장까지 쌓였어요.',
        '영어·중국어 표현도 여기 같이 모아둘게요.'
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
        },
        {
          id: 'chinese',
          icon: '🀄',
          tone: 'amber',
          title: '중국어 노트',
          meta: ['기초 · 회화'],
          desc: '단어와 짧은 회화 표현을 적어두는 자리예요.',
          list: {
            id: 'study-zh',
            placeholder: '단어 · 발음 · 뜻 (예: 谢谢 xièxie 고마워)',
            seed: [
              { text: '你好 nǐ hǎo — 안녕', done: false },
              { text: '谢谢 xièxie — 고마워', done: false }
            ]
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
      map: { at: [31, 57], note: '쇼츠 2편 · 블로그' },
      bubble: [
        '쇼츠 2편 오피스텔 썰 대본 완료 — 다음은 녹음·편집이에요.',
        '블로그는 상태 칩 눌러서 바로 옮기면 돼요.'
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
      sub: '식단 · 몸풀기 · 관리',
      tone: 'green',
      map: { at: [80, 62], note: '오늘 {{day}}요일 식단' },
      bubble: [
        '오늘 {{day}}요일 식단 확인!',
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
          id: 'diet',
          icon: '🥗',
          tone: 'green',
          title: '당뇨·고지혈증 식단',
          meta: ['아침 · 저녁', '반찬 2~3가지'],
          desc: '잡곡밥은 2/3 공기, 채소 → 단백질 → 밥 순서로.',
          chips: ['여주', '미역·다시마 초무침', '등푸른생선', '두부·콩', '톳무침'],
          goto: { label: '🍳 요리 방에서 일주일 식단 짜기', tab: 'cook', part: 'cook-meal' },
          table: [
            ['월', '연두부 · 시금치나물 · 구운 생김', '고등어구이 · 시금치나물 · 백김치'],
            ['화', '달걀찜 · 시금치나물 · 구운 생김', '두부부침 · 양배추찜 · 백김치'],
            ['수', '달걀말이 · 미역무침 · 구운 생김', '삼치구이 · 브로콜리 무침 · 백김치'],
            ['목', '청국장(두부·버섯) · 미역무침 · 생김', '닭안심 채소찜 · 콩나물무침 · 겉절이'],
            ['금', '연두부 · 콩나물무침 · 백김치', '연어구이 · 표고버섯볶음 · 겉절이'],
            ['토', '달걀찜 · 표고버섯볶음 · 구운 생김', '두부부침 · 브로콜리 무침 · 겉절이'],
            ['일', '소고기무국 · 톳무침 · 백김치', '가자미구이 · 톳무침 · 구운 생김']
          ]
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
      id: 'cook',
      emoji: '🍳',
      name: '요리',
      sub: '레시피 · 일주일 식단 · 장보기',
      tone: 'red',
      map: { at: [85, 89], note: '오늘 저녁 메뉴' },
      bubble: [
        '저녁 메뉴 고민되면 일주일 식단부터 짜볼까요?',
        '딸깍에 모아둔 레시피 링크도 여기 붙여두세요.'
      ],
      parts: [
        {
          id: 'recipe',
          icon: '📋',
          tone: 'red',
          title: '내 레시피 & 플랫폼',
          meta: ['딸깍 · 만개의레시피 · 유튜브', '링크 · 메모 저장'],
          desc: '딸깍에 모아둔 레시피 링크를 붙여넣어 관리할 수도 있어요.',
          shortcuts: [
            { label: '딸깍 열기', href: 'https://apps.apple.com/kr/app/id6670229348', strong: true },
            { label: '만개의레시피', href: 'https://www.10000recipe.com/' },
            { label: '유튜브 요리', href: 'https://www.youtube.com/results?search_query=%EC%A7%91%EB%B0%A5+%EB%A0%88%EC%8B%9C%ED%94%BC' },
            { label: '인스타 요리', href: 'https://www.instagram.com/explore/tags/%EC%A7%91%EB%B0%A5/' }
          ],
          recipes: {
            id: 'cook-recipes',
            placeholder: '레시피 이름 (예: 두부조림)',
            seed: [
              { title: '두부조림 — 딸깍에 저장한 집밥', url: '', note: '간장 2 · 고춧가루 1 · 대파 듬뿍', done: false },
              { title: '닭가슴살 수비드 샐러드', url: '', note: '단백질 30g · 소스는 발사믹만', done: false }
            ]
          }
        },
        {
          id: 'meal',
          icon: '🗓️',
          tone: 'green',
          title: '일주일 식단 자동 짜기',
          meta: ['월~일 · 아침·저녁', '톡 눌러 한 칸만 교체'],
          desc: '스타일을 고르고 버튼 한 번이면 일주일이 채워져요. 칸을 누르면 다른 메뉴로 바뀌고, 직접 수정도 돼요.',
          meal: {
            id: 'cook-meal',
            styles: [
              {
                id: 'diabetes',
                label: '당뇨·고지혈증 맞춤',
                breakfast: [
                  '연두부 · 시금치나물 · 구운 생김',
                  '달걀찜 · 콩나물무침 · 백김치',
                  '귀리죽 · 삶은 달걀 · 오이무침',
                  '두유 · 통밀토스트 · 방울토마토',
                  '그릭요거트 · 블루베리 · 아몬드',
                  '닭가슴살 샐러드 · 방울토마토',
                  '청국장 · 두부 · 미역무침',
                  '메밀전병 · 오이무침 · 두유'
                ],
                dinner: [
                  '고등어구이 · 시금치나물 · 백김치',
                  '두부부침 · 양배추찜 · 겉절이',
                  '삼치구이 · 브로콜리무침 · 백김치',
                  '닭안심 채소찜 · 콩나물무침',
                  '연어구이 · 표고버섯볶음 · 겉절이',
                  '가자미구이 · 톳무침 · 구운 생김',
                  '소고기무국 · 톳무침 · 백김치',
                  '병아리콩 스튜 · 샐러드 · 잡곡밥 2/3공기'
                ]
              },
              {
                id: 'protein',
                label: '단백질·든든 집밥',
                breakfast: [
                  '달걀 3개 스크램블 · 통밀토스트',
                  '그릭요거트 · 견과 · 꿀 한 스푼',
                  '소고기 미역국 · 잡곡밥',
                  '닭가슴살 샌드위치 · 우유',
                  '두부 달걀찜 · 잡곡밥 · 김',
                  '프로틴 스무디 · 바나나',
                  '버섯 에그 · 통밀식빵 · 우유'
                ],
                dinner: [
                  '소불고기 · 상추쌈 · 된장국',
                  '닭볶음탕 · 감자 · 잡곡밥',
                  '제육볶음 · 쌈채소 · 달걀찜',
                  '순두부찌개 · 달걀말이',
                  '돼지갈비찜 · 무생채 · 잡곡밥',
                  '훈제오리 · 부추무침 · 쌈',
                  '김치찌개 · 두부 · 달걀말이',
                  '닭갈비 · 양배추 · 쌈'
                ]
              },
              {
                id: 'quick',
                label: '초간단 10분 한끼',
                breakfast: [
                  '두유 · 삶은 달걀 2개',
                  '토스트 · 아메리카노 · 바나나',
                  '시리얼 · 우유 · 블루베리',
                  '그릭요거트 · 그래놀라',
                  '전자레인지 달걀찜 · 김',
                  '바나나 · 아몬드 · 우유',
                  '김밥 한 줄 · 두유'
                ],
                dinner: [
                  '라면 + 달걀 + 파 (국물은 적게)',
                  '비빔밥 · 달걀후라이',
                  '김치볶음밥 · 달걀',
                  '참치마요 덮밥 · 오이',
                  '토마토 파스타 · 샐러드',
                  '만두찜 · 김치 · 콩나물국',
                  '냉모밀 · 삶은 달걀',
                  '참치 김치찌개 · 밥 한 공기'
                ]
              },
              {
                id: 'banchan',
                label: '반찬 2~3가지',
                breakfast: [
                  '잡곡밥 · 미역무침 · 구운 생김',
                  '잡곡밥 · 달걀말이 · 콩나물무침',
                  '죽 · 장아찌 · 김',
                  '잡곡밥 · 두부부침 · 깍두기',
                  '잡곡밥 · 시금치나물 · 멸치볶음',
                  '잡곡밥 · 감자조림 · 김',
                  '잡곡밥 · 오이무침 · 달걀후라이'
                ],
                dinner: [
                  '잡곡밥 · 소고기무국 · 톳무침 · 백김치',
                  '잡곡밥 · 갈치구이 · 시래기된장국 · 무생채',
                  '잡곡밥 · 돼지고기 두루치기 · 콩나물무침',
                  '잡곡밥 · 된장찌개 · 두부부침 · 겉절이',
                  '잡곡밥 · 닭살볶음 · 양배추찜 · 깍두기',
                  '잡곡밥 · 동태찌개 · 미역무침 · 김',
                  '잡곡밥 · 잡채 · 달걀말이 · 백김치'
                ]
              }
            ]
          }
        },
        {
          id: 'grocery',
          icon: '🧺',
          tone: 'amber',
          title: '장보기 · 냉장고 메모',
          meta: ['사야 할 재료', '체크 · 삭제'],
          desc: '짠 식단에 필요한 재료를 생각날 때 적어두세요.',
          list: {
            id: 'cook-grocery',
            placeholder: '살 재료 (예: 두부 1모)',
            seed: []
          }
        }
      ]
    }
  ]
};
