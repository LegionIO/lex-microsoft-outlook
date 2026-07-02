# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Helpers::PermissionGuard do
  let(:host_class) do
    Class.new do
      include Legion::Extensions::Helpers::Lex
      include Legion::Extensions::Microsoft::Outlook::Helpers::PermissionGuard
    end
  end

  subject(:host) { host_class.new }

  let(:graph403) do
    Legion::Extensions::Microsoft::Outlook::GraphError.new('Forbidden', 403, '{}')
  end

  it 'runs the block when the endpoint is not denied' do
    expect(host.guarded_request('mbx:inbox') { 42 }).to eq(42)
  end

  it 'records a denial and opens a backoff window on a 403' do
    expect { host.guarded_request('mbx:inbox') { raise graph403 } }
      .to raise_error(Legion::Extensions::Microsoft::Outlook::GraphError)
    expect(host.permission_denied?('mbx:inbox')).to be(true)
  end

  it 'skips a denied endpoint instead of re-requesting every interval' do
    host.record_denial('mbx:inbox', 'denied')
    called = false
    result = host.guarded_request('mbx:inbox') { called = true }
    expect(called).to be(false)
    expect(result).to include(skipped: true, reason: :permission_denied)
  end

  it 'increases the backoff exponentially across repeated denials' do
    host.record_denial('e', 'x')
    first = host.denial_info('e')[:retry_after]
    host.record_denial('e', 'x')
    second = host.denial_info('e')[:retry_after]
    expect(second).to be > first
    expect(host.denial_info('e')[:count]).to eq(2)
  end

  it 'does not record a denial for a non-403 error' do
    err = Legion::Extensions::Microsoft::Outlook::GraphError.new('Server error', 500, '{}')
    expect { host.guarded_request('e') { raise err } }.to raise_error(err)
    expect(host.permission_denied?('e')).to be(false)
  end
end
