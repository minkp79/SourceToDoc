//@[SSD-000-0]
//@[가나다라마사]
#include "CTester.h"

//#[ ignore
//***************************************************************************
// 요구사항식별자: D-SFR-001
// 파일명        : CTester.cpp
// 최초 작성일   : 2006/02/22
// 마지막 수정일 : 2006/02/22
// 최초 작성자   : SW팀 SW1그룹 SW 홍길동
// 마지막 수정자 : SW팀 SW1그룹 SW 홍길동
// 함수명        : GetDistance
// 설명          : 위경도 값을 방위 값으로 변환
// 입력값        : [IN] dLat_1 : 시작 위도 (단위 : deg)
//                   [IN] dLon_1 : 시각 경도 (단위 : deg)
//                   [IN] dLat_2 : 끝 위도 (단위 : deg)
//                   [IN] dLon_2 : 끝 경도 (단위 : deg)
// 리턴값        : 시작위치에서 끝위치까지 거리 (단위 : m)
// 비고          :
//***************************************************************************
//#]
double CTester::GetDistance(double dLat_1, double dLon_1, double dLat_2, double dLon_2)
{
    /**
    GetBearingNDistance() 함수를 호출한다.
    계산된 거리를 반환한다.
    **/
    double dBearing = 0.;
    double dDistance = 0.;
    GetBearingNDistance(dLat_1, dLon_1, dLat_2, dLon_2, &dBearing, &dDistance);

    return dDistance;
}