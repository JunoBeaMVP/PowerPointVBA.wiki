#### 파워포인트 편집 시 자주 사용될(?) VBA 입니다.

#### 의외로 의미 없이 텍스트 반사효과 또는 그림 반사효과를 사용한 파워포인트 슬라이드를 자주 봅니다.

#### 반사효과가 신기하긴 하지만, 너무 과도하게 사용하면 보기에 좋지 않더군요.

#### 아래 슬라이드는 슬라이드 제목 마다 반사효과를 사용하였는데, 모든 슬라이드에서 일일이 반사효과를 제거하기에는 반복된 작업을 많이 해야 합니다.

![](https://postfiles.pstatic.net/MjAyMzAyMjFfMTI0/MDAxNjc2OTU0NDQzMzM0.zGZmFxoQusFNs90SXeRhkAnoxkVpfOqYR_WCwEBehIUg.MKCfCOBYJQyb77sJ7stHNUHBSHaUWW_6tROSEg-DLm0g.PNG.radiobj5/image.png?type=w773)

#### 그래서 파워포인트 VBA를 이용해서 한꺼번에 제거하는 방법을 찾아보았습니다.

#### 처음에 ChatGPT를 이용해 만들기를 시도했으나 VBA 코드에 컴파일 오류가 발생해서 인터넷 검색을 통해 방법을 찾아보았지만, 텍스트 반사효과를 제거하는 코드는 찾기가 어려웠습니다.

#### 그래서 네이버 지식iN에서 오피스 VBA 관련해서 왕성한 답변을 주시는 Konahn 님께 질문을 드렸고, 한 방에 해결되는 VBA 코드를 알려주셨습니다.

#### 이 자리를 빌어 다시 감사 인사를 전합니다.

#### 네이버 지식iN Konahn 님의 프로필은 아래 링크를 참고하세요.

#### https://kin.naver.com/profile/index.naver?u=aY113Lr0RofDyzW17hYyMWnAVEYfYBogBKgSRiuCb6k%3D

#### 아래는 텍스트 반사효과를 제거해주는 VBA 코드 입니다.

``` 
Sub NoTextReflection()
    Dim oSld As Slide
    Dim oShp As Shape
    
    For Each oSld In ActivePresentation.Slides
        For Each oShp In oSld.Shapes
            If oShp.HasTextFrame Then
                If oShp.TextFrame2.HasText Then
                    oShp.TextFrame2.TextRange.Font.Reflection.Type = msoReflectionTypeNone
                    oShp.Reflection.Type = msoReflectionTypeNone
                End If
            End If
        Next oShp
    Next oSld
End Sub

```

#### 위 코드를 이용해서 파워포인트에 적용해보았습니다.

#### [개발도구]탭 - [Visual Basic]에서 [삽입] - [모듈]을 추가한 다음 위 VBA 코드를 복사 붙여넣기 해서 사용하면 됩니다.

#### 그런 다음 [개발도구]탭 - [매크로]를 실행하면 됩니다

![](https://postfiles.pstatic.net/MjAyMzAyMjFfMjM5/MDAxNjc2OTU0NzkxMTMw.AM_AKmaEEoFXsZZXp6icojs6g9o4smEa8LIzuVx2SyMg.mI-0qQZ1Fg66XBb4MH7lxU3Cxsg4V2AG2mfB83U0N7Ig.PNG.radiobj5/image.png?type=w773)

#### 아래 그림은 위 코드가 적용되어 텍스트 반사효과가 제거된 슬라이드 입니다.

![](https://postfiles.pstatic.net/MjAyMzAyMjFfMjA5/MDAxNjc2OTU0ODk1NTQ2.8-5h5kVVk9Y2ZVJhY1J2bTRxQwe5xQn9H_yOszWSk7wg.9HyGTzpAfz_ZfGB3esD_uRpuE47OnSDhDQqYuEJkdygg.PNG.radiobj5/image.png?type=w773)