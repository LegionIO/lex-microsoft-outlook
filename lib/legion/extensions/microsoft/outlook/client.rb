# frozen_string_literal: true

require 'legion/extensions/microsoft/outlook/helpers/client'
require 'legion/extensions/microsoft/outlook/runners/auth'
require 'legion/extensions/microsoft/outlook/runners/messages'
require 'legion/extensions/microsoft/outlook/runners/folders'
require 'legion/extensions/microsoft/outlook/runners/send'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        # Catalog-invocable entry point. Included last (after all runner
        # requires) so the full API surface is registered at once.
        class Client
          include Helpers::Client
          include Runners::Auth
          include Runners::Messages
          include Runners::Folders
          include Runners::Send
        end
      end
    end
  end
end
