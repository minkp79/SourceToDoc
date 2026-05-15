
class CTester {
protected:
	CInternalMsg m_Internal;        // 내부메시지 객체

	CStatic m_sIcon;				// 아이콘 전시위한 스태틱 컨트롤

	HBITMAP m_hBitmapA;            // 장비가용 아이콘의 비트맵 객체
	HBITMAP m_hBitmapD;            // 기능저하 아이콘의 비트맵 객체
	HBITMAP m_hBitmapU;            // 장비비가용 아이콘의 비트맵 객체


public:
	unsigned int m_TIMER_TOPMOST;		// 타이머
	afx_msg void OnTimer(UINT_PTR nIDEvent);	// 타이머 처리한다
	afx_msg void OnMenuConfiguration(void);    // Configuration 창을 전시한다
	afx_msg void OnMenuConfigFilter(void);    // Filter 창을 전시한다
	afx_msg void OnMenuOSInfo(void);    //자함 정보 설정 창을 전시한다.
	afx_msg void OnMenuTrackList(void);//표적 목록 창을 전시한다.
	afx_msg void OnMenuIdentifierList(void);//식별자 목록 창을 전시한다.
	double void GetDistance(double dLat_1, double dLon_1, double dLat_2, double dLon_2);//위경도 값 변환
};
