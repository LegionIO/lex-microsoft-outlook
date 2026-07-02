# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Helpers::HighWaterMark do
  # Host that includes the helper + the Lex stub (settings/log/cache_connected?).
  let(:host_class) do
    Class.new do
      include Legion::Extensions::Helpers::Lex
      include Legion::Extensions::Microsoft::Outlook::Helpers::HighWaterMark
    end
  end

  subject(:host) { host_class.new }

  let(:messages) do
    [{ 'id' => 'a', 'receivedDateTime' => '2026-01-02T10:00:00Z' },
     { 'id' => 'b', 'receivedDateTime' => '2026-01-01T10:00:00Z' }]
  end

  it 'keys the HWM as outlook:hwm:<mailbox>:<folder>' do
    expect(host.hwm_key(mailbox: 'u@x.com', folder: 'inbox')).to eq('outlook:hwm:u@x.com:inbox')
  end

  it 'returns all messages when no HWM is stored yet' do
    expect(host.new_messages(mailbox: 'm', folder: 'inbox', messages: messages).size).to eq(2)
  end

  it 'filters to strictly-newer messages after the HWM advances' do
    host.update_hwm_from_messages(mailbox: 'm', folder: 'inbox', messages: messages)
    # Same batch again → nothing new (guards against re-ingest).
    expect(host.new_messages(mailbox: 'm', folder: 'inbox', messages: messages)).to be_empty
  end

  it 'survives a simulated daemon restart via trace persist/restore (no re-ingest)' do
    host.update_hwm_from_messages(mailbox: 'm', folder: 'inbox', messages: messages)

    trace_store = []
    memory = Object.new
    memory.define_singleton_method(:store_trace) do |type:, content_payload:, domain_tags:, **|
      trace_store << { trace_type: type, content_payload: content_payload, domain_tags: domain_tags }
    end
    memory.define_singleton_method(:retrieve_by_domain) { |**| trace_store }
    allow(host).to receive(:memory_runner).and_return(memory)

    host.persist_hwm_as_trace

    # Fresh host = restart; HWM map is empty until restored.
    fresh = host_class.new
    allow(fresh).to receive(:memory_runner).and_return(memory)
    fresh.restore_hwm_from_traces

    expect(fresh.new_messages(mailbox: 'm', folder: 'inbox', messages: messages)).to be_empty
  end
end
