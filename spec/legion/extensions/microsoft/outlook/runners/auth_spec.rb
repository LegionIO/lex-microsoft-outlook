# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Runners::Auth do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  let(:token_manager) { Legion::Extensions::Identity::Entra::Helpers::TokenManager }

  describe '#status' do
    it 'returns { authenticated, qualifier } sourced from TokenManager for the resolved qualifier' do
      OutlookSpec.settings = { auth: { qualifier: :delegated }, ingest: {} }
      expect(token_manager).to receive(:authenticated?).with(:delegated).and_return(true)
      expect(client.status[:result]).to eq(authenticated: true, qualifier: :delegated)
    end

    it 'passes the qualifier explicitly — an :application install checks app-only state' do
      OutlookSpec.settings = { auth: { qualifier: :application }, ingest: {} }
      expect(token_manager).to receive(:authenticated?).with(:application).and_return(false)
      expect(client.status[:result]).to eq(authenticated: false, qualifier: :application)
    end

    it 'sources auth state from TokenManager, not a legacy connect-status store' do
      source = File.read(File.expand_path(
                           '../../../../../../lib/legion/extensions/microsoft/outlook/runners/auth.rb', __dir__
                         ))
      # No call into a legacy connect-status store (a bare mention in a
      # comment is fine — we assert there is no code reference).
      code = source.lines.reject { |l| l.strip.start_with?('#') }.join
      expect(code).not_to match(/connect_status|ConnectStatus/i)
      expect(source).to include('outlook_authenticated?')
    end
  end
end
