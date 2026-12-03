"""Pytest checks of the actual TypeScript analytics via a JSON subprocess bridge."""
import json
import os
from pathlib import Path
import shutil
import subprocess
import pytest

ROOT = Path(__file__).resolve().parents[2]
NOW = 1791633600000  # 2026-10-10 12:00 UTC; subprocess timezone is fixed.
DAY = 86400000
START = NOW - 6 * DAY - 12 * 3600000

@pytest.fixture
def analytics():
    node = os.environ.get('CARSPOT_NODE') or shutil.which('node')
    assert node, 'Node.js is required'
    def run(**payload):
        result = subprocess.run(
            [node, '--experimental-strip-types',
             str(ROOT / 'tests/lab5/analytics_bridge.mjs')],
            input=json.dumps({'now': NOW, **payload}),
            text=True, capture_output=True, timeout=20,
            cwd=ROOT, env={**os.environ, 'TZ': 'UTC'},
        )
        assert result.returncode == 0, result.stderr
        return json.loads(result.stdout)
    return run

@pytest.fixture
def history_record():
    def make(visit_id='v1', paid_at=NOW, amount=500, method='cash'):
        visit = {
            'id': visit_id, 'entry_at_ms': paid_at - 3600000,
            'exited_at_ms': paid_at, 'payment': {
                'paid_at_ms': paid_at, 'departure_at_ms': paid_at,
                'amount': amount, 'method': method,
            },
        }
        return {'_id': visit_id, 'spot_id': 'removed', 'visit': visit}
    return make

@pytest.mark.parametrize('days', [7, 30, 90])
def test_empty_period(analytics, days):
    result = analytics(days=days)
    assert len(result['daily']) == days
    assert result['total'] == 0
    assert result['occupancy'] is None
    assert result['averagePayment'] is None
    assert result['averageDurationMs'] is None

@pytest.mark.parametrize('paid_at,count', [
    (START - 1, 0), (START, 1), (NOW, 1), (NOW + 1, 0),
], ids=['before-start', 'at-start', 'at-now', 'after-now'])
def test_payment_boundaries(analytics, history_record, paid_at, count):
    result = analytics(history=[history_record(paid_at=paid_at)])
    assert result['paymentCount'] == count
    assert result['total'] == 500 * count

@pytest.mark.parametrize('status,occupancy', [
    ('available', 0), ('occupied', 100), ('maintenance', 0),
])
def test_occupancy(analytics, status, occupancy):
    spot = {'status': status, 'vehicle_type': 'car', 'active_visit': None}
    result = analytics(spots=[spot])
    assert result['occupancy'] == occupancy
    assert result['status'][status] == 1
    assert result['vehicles']['car'][status] == 1

def test_archive_precedence(analytics, history_record):
    record = history_record(amount=900)
    active = {**record['visit'], 'exited_at_ms': None,
              'payment': {**record['visit']['payment'], 'amount': 500}}
    spot = {'status': 'occupied', 'vehicle_type': 'car', 'active_visit': active}
    result = analytics(spots=[spot], history=[record])
    assert result['total'] == 900
    assert result['paymentCount'] == 1
    assert result['completedCount'] == 1

def test_average_and_daily_sum(analytics, history_record):
    result = analytics(history=[
        history_record('a', NOW - DAY, 500),
        history_record('b', NOW, 1500, 'card'),
    ])
    assert result['total'] == 2000
    assert result['averagePayment'] == 1000
    assert result['averageDurationMs'] == 3600000
    assert sum(day['amount'] for day in result['daily']) == 2000

def test_mixed_payment_counted_once(analytics, history_record):
    record = history_record(amount=501, method='mixed')
    record['visit']['payment'].update(cash_amount=100, card_amount=401)
    result = analytics(history=[record])
    assert result['total'] == 501
    assert result['methods']['mixed'] == {'amount': 501, 'count': 1}
    assert result['methods']['cash']['amount'] == 0
    assert result['methods']['card']['amount'] == 0
