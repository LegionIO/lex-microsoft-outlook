# frozen_string_literal: true

require 'spec_helper'

RSpec.describe Legion::Extensions::Outlook::Helpers::Client do
  subject(:client) { Legion::Extensions::Outlook::Client.new }

  describe '#mailbox_path' do
    context 'when qualifier is :delegated' do
      before do
        Legion::Settings.stub!(:outlook, auth: { qualifier: :delegated })
      end

      it 'returns "me" when mailbox is nil' do
        expect(client.mailbox_path(nil)).to eq('me')
      end

      it 'returns "me" when mailbox is "me"' do
        expect(client.mailbox_path('me')).to eq('me')
      end

      it 'still returns "me" for any other value (delegated token is always the signed-in user)' do
        expect(client.mailbox_path('someone@example.com')).to eq('me')
      end

      it 'returns "me" when called with no argument' do
        expect(client.mailbox_path).to eq('me')
      end
    end

    context 'when qualifier is :application' do
      before do
        Legion::Settings.stub!(:outlook, auth: { qualifier: :application })
      end

      it 'raises NotImplementedError (app-only branch delivered in separate issue)' do
        expect { client.mailbox_path('user@example.com') }
          .to raise_error(NotImplementedError)
      end
    end
  end

  describe '#entra_token' do
    it 'reads the qualifier from outlook.auth.qualifier and calls TokenManager' do
      Legion::Settings.stub!(:outlook, auth: { qualifier: :delegated })
      expect(
        Legion::Extensions::IdentityEntra::Helpers::TokenManager
      ).to receive(:load_token).with(:delegated).and_return('tok_delegated')

      expect(client.entra_token).to eq('tok_delegated')
    end

    it 'passes a different qualifier when the setting is changed' do
      Legion::Settings.stub!(:outlook, auth: { qualifier: :application })
      expect(
        Legion::Extensions::IdentityEntra::Helpers::TokenManager
      ).to receive(:load_token).with(:application).and_return('tok_app')

      expect(client.entra_token).to eq('tok_app')
    end

    it 'does NOT hardcode :delegated — qualifier comes from the setting' do
      # Verify source: Helpers::Client#entra_token must read the setting,
      # not call load_token(:delegated) directly.
      source = File.read(
        File.expand_path('../../../lib/legion/extensions/outlook/helpers/client.rb', __dir__)
      )
      # Must not contain the literal symbol :delegated in the load_token call
      expect(source).not_to match(/load_token\s*\(\s*:delegated\s*\)/)
    end
  end
end
