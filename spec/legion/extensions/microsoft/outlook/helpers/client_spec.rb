# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Microsoft::Outlook::Helpers::Client do
  subject(:client) { Legion::Extensions::Microsoft::Outlook::Client.new }

  def qualifier!(qual)
    OutlookSpec.settings = { auth: { qualifier: qual }, ingest: {} }
  end

  describe '#mailbox_path (:delegated)' do
    before { qualifier!(:delegated) }

    it 'returns "me" for nil, "me", and any explicit mailbox' do
      expect(client.mailbox_path(nil)).to eq('me')
      expect(client.mailbox_path('me')).to eq('me')
      expect(client.mailbox_path('someone@example.com')).to eq('me')
      expect(client.mailbox_path).to eq('me')
    end
  end

  describe '#mailbox_path (:application)' do
    before { qualifier!(:application) }

    it 'hard-raises on nil, blank, and "me"' do
      expect { client.mailbox_path(nil) }.to raise_error(ArgumentError)
      expect { client.mailbox_path('') }.to raise_error(ArgumentError)
      expect { client.mailbox_path('  ') }.to raise_error(ArgumentError)
      expect { client.mailbox_path('me') }.to raise_error(ArgumentError)
      expect { client.mailbox_path('ME') }.to raise_error(ArgumentError)
    end

    it 'rejects a bare "users" with no UPN' do
      expect { client.mailbox_path('users') }.to raise_error(ArgumentError)
    end

    it 'returns users/{upn} for a valid UPN' do
      expect(client.mailbox_path('user@example.com')).to eq('users/user@example.com')
    end
  end

  describe '#entra_token' do
    it 'reads the qualifier from the setting and calls the real Entra TokenManager' do
      qualifier!(:delegated)
      expect(Legion::Extensions::Identity::Entra::Helpers::TokenManager)
        .to receive(:load_token).with(:delegated).and_return('tok_delegated')
      expect(client.entra_token).to eq('tok_delegated')
    end

    it 'passes :application when the setting is changed (never hardcoded)' do
      qualifier!(:application)
      expect(Legion::Extensions::Identity::Entra::Helpers::TokenManager)
        .to receive(:load_token).with(:application).and_return('tok_app')
      expect(client.entra_token).to eq('tok_app')
    end

    it 'does not hardcode :delegated in the source' do
      source = File.read(File.expand_path(
                           '../../../../../../lib/legion/extensions/microsoft/outlook/helpers/client.rb', __dir__
                         ))
      expect(source).not_to match(/load_token\s*\(\s*:delegated\s*\)/)
    end
  end

  describe '503-not-404 readiness gate' do
    before { qualifier!(:delegated) }

    it 'raises NotAuthenticated (status 503) when the qualifier has no token' do
      Legion::Extensions::Identity::Entra::Helpers::TokenManager.stubbed_authenticated = { delegated: false }
      expect { client.graph_connection }
        .to raise_error(Legion::Extensions::Microsoft::Outlook::NotAuthenticated) { |e| expect(e.status).to eq(503) }
    end

    it 'builds a connection when authenticated' do
      Legion::Extensions::Identity::Entra::Helpers::TokenManager.stubbed_authenticated = { delegated: true }
      expect(client.graph_connection).to be_a(Faraday::Connection)
    end

    it 'checks the resolved qualifier explicitly (application, not delegated)' do
      qualifier!(:application)
      expect(Legion::Extensions::Identity::Entra::Helpers::TokenManager)
        .to receive(:authenticated?).with(:application).and_return(false)
      expect { client.graph_connection }
        .to raise_error(Legion::Extensions::Microsoft::Outlook::NotAuthenticated)
    end
  end
end
