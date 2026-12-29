(() => {
    'use strict';

    // 버전 표시는 부가 정보다. 조회에 실패해도 다운로드 링크는 그대로 최신 파일을 받는다.
    async function showLatestVersion(card) {
        const { repo, asset: assetName } = card.dataset;
        try {
            const response = await fetch(`https://api.github.com/repos/${repo}/releases/latest`);
            if (!response.ok) return;
            const release = await response.json();
            const parts = [release.tag_name];
            if (release.published_at) {
                parts.push(new Date(release.published_at).toLocaleDateString('ko-KR'));
            }
            const asset = (release.assets || []).find((item) => item.name === assetName);
            if (asset) parts.push(`${(asset.size / 1024 / 1024).toFixed(1)}MB`);
            card.querySelector('.download-meta').textContent = parts.join(' · ');
        } catch (error) {
            console.warn('Release information could not be loaded', repo, error);
        }
    }

    document.querySelectorAll('.download-card[data-repo]').forEach(showLatestVersion);
})();
