# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Actor::MailboxPoller do
  subject(:actor) { described_class.allocate }

  def with_settings(hash)
    OutlookSpec.settings = hash
  end

  describe 'off-by-default posture' do
    it 'is an Actors::Every subclass' do
      expect(described_class.ancestors).to include(Legion::Extensions::Actors::Every)
    end

    it 'is disabled by default (ingest.enabled defaults false)' do
      with_settings({ auth: { qualifier: :delegated }, ingest: {} })
      allow(actor).to receive(:memory_available?).and_return(true)
      expect(actor.enabled?).to be(false)
    end

    it 'does not store traces by default' do
      with_settings({ auth: { qualifier: :delegated }, ingest: {} })
      expect(actor.store_traces?).to be(false)
    end

    it 'returns generate_task? == false (avoids the 1.9.41 Sequel bug)' do
      expect(actor.generate_task?).to be(false)
    end

    it 'does not run immediately' do
      expect(actor.run_now?).to be(false)
    end
  end

  describe '#summarize' do
    it 'HTML-strips and caps the body into a summary (never the full body)' do
      html = "<p>Hello <b>world</b></p>#{'x' * 5000}"
      summary = actor.send(:summarize, { 'body' => { 'content' => html } })
      expect(summary).not_to include('<')
      expect(summary.length).to be <= described_class::SUMMARY_CAP
    end
  end

  describe 'ingest tagging' do
    it 'tags stored traces untrusted + quarantine' do
      with_settings({ auth: { qualifier: :delegated }, ingest: { enabled: true, store_traces: true } })
      captured = {}
      memory = Object.new
      memory.define_singleton_method(:store_trace) { |**kw| captured.merge!(kw) }
      allow(actor).to receive(:memory_runner).and_return(memory)

      actor.send(:ingest, mailbox: 'u@x.com', folder: 'inbox',
                          message: { 'body' => { 'content' => 'hi' } })

      expect(captured[:domain_tags]).to include('untrusted', 'quarantine', 'outlook', 'mailbox:u@x.com')
      expect(captured[:provenance]).to eq(:untrusted)
    end
  end
end
