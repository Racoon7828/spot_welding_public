// -*- coding: utf-8 -*-
// 3D 미리보기 STL 로딩·파싱을 메인 스레드에서 완전히 분리한다.
//
// STLLoader.parse + 회전/법선/바운딩 계산이 판넬이 많은 도면에서는 몇 초~
// 수십 초 걸리는 순수 동기 연산이다 - 메인 스레드(app.js)에서 그대로 돌리면
// 그동안 브라우저 렌더링/클릭 처리가 전부 막혀 프로그램 자체가 멈춘 것처럼
// 보였다(실제로 지적받음 - "3D 로딩 중 전환하면 멈춤", "로딩 끝나면 풀림").
//
// 파일도 여기서 직접 받는다 - 예전엔 app.js가 파이썬에서 base64로 받은
// 뒤 그 문자열을 워커로 넘겼는데, 정점 수백만 개짜리 큰 STL에서 그 base64
// 인코딩 + JSON-RPC 전송 자체가 10~30초씩 걸리는 게 실측으로 확인됐다(GUI
// 로그의 [3D] 타이밍 참고 - 파싱은 1~2초인데 "파일 수신"만 압도적으로
// 컸다). Worker에서도 fetch()가 되므로, 아예 URL을 받아 여기서 직접
// 내려받는다 - base64 왕복이 통째로 없어진다.
importScripts('vendor/three.min.js', 'vendor/STLLoader.js');

self.onmessage = async function (e) {
  const { requestId, url } = e.data;
  try {
    const t0 = performance.now();
    const resp = await fetch(url);
    if (!resp.ok) throw new Error(`STL 다운로드 실패: HTTP ${resp.status}`);
    const buffer = await resp.arrayBuffer();
    const t1 = performance.now();

    const geometry = new THREE.STLLoader().parse(buffer);

    // app.js의 showInlinePreview와 완전히 같은 순서/이유로 회전시킨다(자세한
    // 이유는 그쪽 주석 참고) - 결과가 갈리면 안 되므로 로직을 그대로 옮겼다.
    geometry.rotateX(-Math.PI / 2);
    geometry.computeBoundingBox();
    const size = new THREE.Vector3();
    geometry.boundingBox.getSize(size);
    if (size.z > size.x) {
      geometry.rotateY(Math.PI / 2);
    }
    geometry.computeVertexNormals();
    geometry.computeBoundingSphere();
    const t2 = performance.now();

    const position = geometry.attributes.position.array;
    const normal = geometry.attributes.normal.array;
    const bb = geometry.boundingBox;
    const bs = geometry.boundingSphere;

    self.postMessage({
      requestId,
      ok: true,
      position,
      normal,
      bbMin: [bb.min.x, bb.min.y, bb.min.z],
      bbMax: [bb.max.x, bb.max.y, bb.max.z],
      bsCenter: [bs.center.x, bs.center.y, bs.center.z],
      bsRadius: bs.radius,
      fetchMs: t1 - t0,
      parseMs: t2 - t1,
    }, [position.buffer, normal.buffer]);
  } catch (err) {
    self.postMessage({ requestId, ok: false, error: String(err && err.message || err) });
  }
};
